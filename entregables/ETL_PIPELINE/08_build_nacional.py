"""ATLAS COLOMBIA 2027 – Paso 8: voto nacional reciente por municipio (presidenciales 2018-2026, Senado y Cámara 2026).

Salidas en data/clean/:
- fact_presidenciales.csv   (largo: municipio × elección × candidato)
- fact_voto_nacional.csv    (ancho: una fila por municipio con lo esencial de 2022-2026)
Uso: python etl/08_build_nacional.py   (después de 07_download_2026.py y 01_build_data.py)
"""
import os, json, difflib
import numpy as np, pandas as pd, geopandas as gpd
from shapely.geometry import shape
from common import *

V = os.path.join(RAW, 'votos2026')
J = lambda n: json.load(open(os.path.join(V, n), encoding='utf-8'))
mun = pd.read_csv(os.path.join(CLEAN, 'dim_municipios.csv'), dtype={'codigo_divipola': str, 'departamento_id': str})
NAME = dict(zip(mun.codigo_divipola, mun.nombre_municipio))

# ---------------------------------------------------------------- nombre (depto, municipio) -> código
pg = J('presidenciales_geom_2026.json')
gm = gpd.read_file(os.path.join(OUT, 'MUNICIPIOS_COLOMBIA_MGN_simplificado.geojson'))[['mpio', 'geometry']]
gm['geometry'] = gm.geometry.make_valid().buffer(0)
rows = []
for f in pg:
    try:
        geom = shape({'type': 'Polygon', 'coordinates': f['g']['rings']}).buffer(0)
        rows.append(dict(dk=norm(f['a']['nombreDepartamento']), mk=norm(f['a']['nombreMunicipio']), geometry=geom.representative_point()))
    except Exception:
        pass
pts = gpd.GeoDataFrame(rows, crs=4326)
sj = gpd.sjoin(pts, gm, predicate='within', how='left')
key2code = {(r.dk, r.mk): r.mpio for r in sj.itertuples() if isinstance(r.mpio, str)}
# respaldo por nombre (normalizado) dentro del departamento
mun['dk'] = mun.nombre_departamento.map(norm); mun['mk'] = mun.nombre_municipio.map(norm)
by_dep = {d: dict(zip(g.mk, g.codigo_divipola)) for d, g in mun.groupby('dk')}
ALIAS_DEP = {'BOGOTA D C': 'BOGOTA D C', 'SAN ANDRES': 'SAN ANDRES PROVIDENCIA Y SANTA CATALINA', 'VALLE': 'VALLE DEL CAUCA',
             'NORTE DE SAN': 'NORTE DE SANTANDER', 'GUAJIRA': 'LA GUAJIRA'}
def code_for(dep, mn):
    dk, mk = norm(dep), norm(mn)
    if (dk, mk) in key2code: return key2code[(dk, mk)], 'geometría'
    cand = difflib.get_close_matches(dk, list(by_dep), n=1, cutoff=0.6)
    if not cand:
        for a, b in ALIAS_DEP.items():
            if a in dk: cand = [b]
    if not cand or cand[0] not in by_dep: return None, None
    names = by_dep[cand[0]]
    if mk in names: return names[mk], 'nombre'
    m = difflib.get_close_matches(mk, list(names), n=1, cutoff=0.8)
    return (names[m[0]], 'nombre aproximado') if m else (None, None)

# ---------------------------------------------------------------- presidenciales (largo)
p = pd.DataFrame(J('presidenciales_municipio.json'))
keys = p[['nombreDepartamento', 'nombreMunicipio']].drop_duplicates()
cm = {}
for r in keys.itertuples():
    cm[(r.nombreDepartamento, r.nombreMunicipio)] = code_for(r.nombreDepartamento, r.nombreMunicipio)
p['codigo_divipola'] = [cm[(a, b)][0] for a, b in zip(p.nombreDepartamento, p.nombreMunicipio)]
p['metodo_codigo'] = [cm[(a, b)][1] for a, b in zip(p.nombreDepartamento, p.nombreMunicipio)]
sin = p[p.codigo_divipola.isna()][['nombreDepartamento', 'nombreMunicipio']].drop_duplicates()
print('presidenciales: municipios sin código', len(sin), sin.head(10).values.tolist())
p = p[p.codigo_divipola.notna()].copy()
p['anio'] = p['año'].astype(int); p['vuelta'] = np.where(p.vueltaPresidencial.str.startswith('Primera'), 1, 2)
p['tipo'] = np.where(p.Espectro.isin(['Voto en Blanco', 'Votos Nulos', 'Votos No Marcados']), p.Espectro, 'Candidato')
p = p.groupby(['codigo_divipola', 'anio', 'vuelta', 'Candidato', 'Partido', 'Espectro', 'tipo', 'metodo_codigo'], as_index=False).Votos.sum()
val = p[p.tipo.isin(['Candidato', 'Voto en Blanco'])].groupby(['codigo_divipola', 'anio', 'vuelta']).Votos.sum().rename('validos')
p = p.join(val, on=['codigo_divipola', 'anio', 'vuelta'])
p['porcentaje'] = (p.Votos / p.validos).round(4)
p['nombre_municipio'] = p.codigo_divipola.map(NAME)
p['fuente_id'] = 'F-ESRI-PRES'
p = p.rename(columns={'Candidato': 'candidato', 'Partido': 'partido', 'Espectro': 'espectro', 'Votos': 'votos'})
p.to_csv(
    os.path.join(CLEAN, 'fact_presidenciales.csv'), index=False, encoding='utf-8-sig')
print('fact_presidenciales', len(p), 'filas;', p.codigo_divipola.nunique(), 'municipios')

# ---------------------------------------------------------------- ancho por municipio
W = mun[['codigo_divipola', 'nombre_municipio', 'departamento_id', 'nombre_departamento']].copy().set_index('codigo_divipola')
def esp_share(anio, vuelta):
    x = p[(p.anio == anio) & (p.vuelta == vuelta) & (p.tipo == 'Candidato')]
    t = x.pivot_table(index='codigo_divipola', columns='espectro', values='votos', aggfunc='sum').fillna(0)
    return t.div(x.groupby('codigo_divipola').validos.first(), axis=0)
for (a, v) in ((2026, 1), (2022, 1), (2018, 1)):
    s = esp_share(a, v)
    for col, lab in (('Izquierda', 'izq'), ('Centro Izquierda', 'cizq'), ('Centro', 'cen'), ('Centro Derecha', 'cder'), ('Derecha', 'der')):
        if col in s: W[f'pres{a % 100}_{v}v_{lab}'] = s[col].round(4)
for a in (2026, 2022, 2018):
    x = p[(p.anio == a) & (p.vuelta == 2) & (p.tipo == 'Candidato')].sort_values('votos', ascending=False)
    w = x.groupby('codigo_divipola').head(1).set_index('codigo_divipola')
    W[f'pres{a % 100}_2v_ganador'] = w.candidato
    W[f'pres{a % 100}_2v_espectro_ganador'] = w.espectro
    W[f'pres{a % 100}_2v_pct_ganador'] = w.porcentaje
    izq = x[x.espectro.isin(['Izquierda', 'Centro Izquierda'])].groupby('codigo_divipola').porcentaje.sum()
    W[f'pres{a % 100}_2v_izq'] = izq.round(4)
x2 = p[(p.anio == 2026) & (p.vuelta == 2) & (p.tipo == 'Candidato')].sort_values('votos', ascending=False)
W['pres26_2v_margen_pts'] = (x2.groupby('codigo_divipola').porcentaje.apply(lambda s: s.iloc[0] - (s.iloc[1] if len(s) > 1 else 0)) * 100).round(2)
x = p[(p.anio == 2026) & (p.vuelta == 1) & (p.tipo == 'Candidato')].sort_values('votos', ascending=False)
w = x.groupby('codigo_divipola').head(1).set_index('codigo_divipola')
W['pres26_1v_ganador'] = w.candidato; W['pres26_1v_pct_ganador'] = w.porcentaje
W['swing_izq_22_26_2v_pts'] = ((W.pres26_2v_izq - W.pres22_2v_izq) * 100).round(2)
W['bloque_2026'] = np.where(W.pres26_2v_izq.isna(), None, np.where(W.pres26_2v_izq >= .5, 'Izquierda (Cepeda)', 'Derecha (De la Espriella)'))
W['pres_2026_2v_validos'] = p[(p.anio == 2026) & (p.vuelta == 2)].groupby('codigo_divipola').validos.first()

def lista(n):
    k = norm(n)
    for pat, lb in (('PACTO HISTORICO', 'Pacto Histórico'), ('CENTRO DEMOCRATICO', 'Centro Democrático'), ('PARTIDO DE LA U', 'La U'),
                    ('UNION POR LA GENTE', 'La U'), ('LIBERAL', 'Liberal'), ('CONSERVADOR', 'Conservador'), ('ALIANZA POR COLOMBIA', 'Alianza por Colombia'),
                    ('CAMBIO RADICAL', 'Cambio Radical – Alma'), ('FRENTE AMPLIO', 'Frente Amplio Unitario'), ('MINGA', 'Unidad en Minga'),
                    ('ALTERNATIVO INDIGENA', 'MAIS'), ('AHORA COLOMBIA', 'Ahora Colombia'), ('AUTORIDADES INDIGENAS', 'AICO'),
                    ('FUERZA CIUDADANA', 'Fuerza Ciudadana'), ('CREEMOS', 'Creemos'), ('SALVACION NACIONAL', 'Salvación Nacional')):
        if pat in k: return lb
    return None if (not k or k == 'CANDIDATOS TOTALES') else 'Otras listas'
for corp in ('senado', 'camara'):
    d = pd.DataFrame(J(f'{corp}_municipio_2026.json')).drop_duplicates('codigoMunicipioCompleto').set_index('codigoMunicipioCompleto')
    W[f'{corp}26_ganador'] = d.Partido_Ganador.map(lista)
    W[f'{corp}26_pct_ganador'] = (d.Votos_Ganador / d.votos_validos.replace(0, np.nan)).round(4)
    if corp == 'senado':
        W['potencial_2026'] = d.Potencial_Electoral
        W['participacion_senado26'] = ((d.votos_validos + d.votos_nulos.fillna(0) + d.votos_no_marcados.fillna(0)) / d.Potencial_Electoral.replace(0, np.nan)).round(4)
cd = pd.DataFrame(J('cd_senado_2026.json')).drop_duplicates('mpio_cdpmp').set_index('mpio_cdpmp')
W['cd_senado26_pct'] = (cd.pct_cd_senado_2026 / (100 if cd.pct_cd_senado_2026.max() > 1.5 else 1)).round(4)
# puestos ganados por lista (Senado 2026)
pu = gpd.read_file(os.path.join(RAW, 'puestos', 'puestos_senado_2026.geojson'))
pu = pu.drop_duplicates('codigoPuesto'); pu = pu[~pu.nombrePuesto.map(norm).str.contains('PUESTO CENSO')]
pu['ls'] = pu.Partido_Ganador.map(lista)
pp = pu.groupby(['codigoMunicipioCompleto', 'ls']).size().unstack(fill_value=0)
W['puestos_2026'] = pp.sum(axis=1)
W['puestos_ganados_senado26'] = pp.apply(lambda r: '; '.join(f'{k} {v}' for k, v in r.sort_values(ascending=False).items() if v > 0), axis=1)
W['fuente_id'] = 'F-ESRI-PRES;F-ESRI-2026'
W = W.reset_index()
W.to_csv(os.path.join(CLEAN, 'fact_voto_nacional.csv'), index=False, encoding='utf-8-sig')
print('fact_voto_nacional', len(W), 'municipios; con presidencial 2026:', W.pres26_2v_izq.notna().sum(), '; con Senado 2026:', W.senado26_ganador.notna().sum())
print(W[['nombre_municipio', 'pres26_2v_ganador', 'pres26_2v_pct_ganador', 'pres26_2v_izq', 'swing_izq_22_26_2v_pts', 'senado26_ganador', 'cd_senado26_pct']].head(5).to_string())
