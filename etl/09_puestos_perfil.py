"""ATLAS COLOMBIA 2027 – Paso 9: perfil sociodemográfico de cada puesto de votación.

Cruza cada puesto (Senado/Cámara 2026) con el sector censal DANE 2018 que lo contiene y le asigna el perfil del
sector: estrato predominante, % mayores de 60, % jóvenes, % educación superior, % sin acueducto, % internet, etc.
Es el perfil del ENTORNO del puesto (su sector), no de sus votantes: los votantes pueden vivir en otros sectores.
Salida: data/clean/fact_puestos_2026.csv
"""
import os, json
import numpy as np, pandas as pd, geopandas as gpd
from common import *

SP = os.path.join(RAW, 'sectores'); PU = os.path.join(RAW, 'puestos')
s = gpd.read_file(os.path.join(SP, 'sectores_personas.geojson'))
vv = pd.DataFrame(json.load(open(os.path.join(SP, 'sectores_vivienda.json'), encoding='utf-8'))).drop_duplicates('ID_UNIFICADO').set_index('ID_UNIFICADO')
s = s.join(vv, on='ID_UNIFICADO', rsuffix='_v')
s['geometry'] = s.geometry.make_valid()
N = lambda c: pd.to_numeric(s[c], errors='coerce').fillna(0)
pop = N('SEXO_TOTAL').replace(0, np.nan); viv = N('TOTAL_VIVIENDAS').replace(0, np.nan)
est = s[[f'ESTRATO_{i}' for i in range(1, 7)]].apply(pd.to_numeric, errors='coerce').fillna(0)
S = gpd.GeoDataFrame(dict(
    sector_id=s.ID_UNIFICADO.astype(str), sector_tipo=np.where(s.CLASE.astype(str).str.lower().str.startswith('urb'), 'Urbano', 'Rural'),
    sector_poblacion_2018=N('SEXO_TOTAL'),
    sector_estrato_predominante=np.where(est.sum(axis=1) > 0, est.values.argmax(axis=1) + 1, np.nan),
    sector_pct_mayores_60=((N('EDAD_60_64') + N('EDAD_65_69') + N('TOTAL_MAYORES_70')) / pop).round(4),
    sector_pct_jovenes_15_29=((N('EDAD_15_19') + N('EDAD_20_24') + N('EDAD_25_29')) / pop).round(4),
    sector_pct_educ_superior=((N('NIVEL_EDUC_UNIVERSITARIA') + N('NIVEL_EDUC_ESP_MAES_DOC') + N('NIVEL_EDUC_TECNICA_TECNOLOGO')) / pop).round(4),
    sector_pct_indigena=(N('GRUPO_ETNICO_INDIGENA') / pop).round(4),
    sector_pct_afro=((N('GRUPO_ETNICO_NEGRO') + N('GRUPO_ETNICO_RAIZAL') + N('GRUPO_ETNICO_PALANQUERO')) / pop).round(4),
    sector_pct_migrantes=(N('LUG_NAC_OTRO_PAIS') / pop).round(4),
    sector_pct_sin_acueducto=(N('ACUEDUCTO_NO') / viv).round(4),
    sector_pct_internet=(N('INTERNET_SI') / viv).round(4)), geometry=s.geometry, crs=4326)
import gc; del s, vv, est, pop, viv; gc.collect()

def lista(n):
    k = norm(n)
    for pat, lb in (('PACTO HISTORICO', 'Pacto Histórico'), ('CENTRO DEMOCRATICO', 'Centro Democrático'), ('PARTIDO DE LA U', 'La U'),
                    ('UNION POR LA GENTE', 'La U'), ('LIBERAL', 'Liberal'), ('CONSERVADOR', 'Conservador'), ('ALIANZA POR COLOMBIA', 'Alianza por Colombia'),
                    ('CAMBIO RADICAL', 'Cambio Radical – Alma'), ('FRENTE AMPLIO', 'Frente Amplio Unitario'), ('MINGA', 'Unidad en Minga'),
                    ('ALTERNATIVO INDIGENA', 'MAIS'), ('AHORA COLOMBIA', 'Ahora Colombia'), ('AUTORIDADES INDIGENAS', 'AICO'),
                    ('FUERZA CIUDADANA', 'Fuerza Ciudadana'), ('CREEMOS', 'Creemos'), ('SALVACION NACIONAL', 'Salvación Nacional')):
        if pat in k: return lb
    return None if (not k or k == 'CANDIDATOS TOTALES') else 'Otras listas'
sen = gpd.read_file(os.path.join(PU, 'puestos_senado_2026.geojson')).drop_duplicates('codigoPuesto')
cam = gpd.read_file(os.path.join(PU, 'puestos_camara_2026.geojson')).drop_duplicates('codigoPuesto').set_index('codigoPuesto')
P = sen[sen.geometry.notna() & ~sen.geometry.is_empty].copy()
P['es_puesto_censo'] = P.nombrePuesto.map(norm).str.contains('PUESTO CENSO')
P['participacion_senado26'] = ((P.votos_validos.fillna(0) + P.votos_nulos.fillna(0) + P.votos_no_marcados.fillna(0)) / P.potencial.replace(0, np.nan)).round(4)
P['ganador_senado26'] = P.Partido_Ganador.map(lista)
P['pct_ganador_senado26'] = (P.Votos_Ganador / P.votos_validos.replace(0, np.nan)).round(4)
P['ganador_camara26'] = P.codigoPuesto.map(cam.Partido_Ganador).map(lista)
P['pct_ganador_camara26'] = (P.codigoPuesto.map(cam.Votos_Ganador) / P.codigoPuesto.map(cam.votos_validos).replace(0, np.nan)).round(4)
J = gpd.sjoin(P, S, predicate='within', how='left').drop(columns='index_right')
J = J[~J.index.duplicated(keep='first')]
# puestos fuera de todo polígono (borde/costa): sector más cercano a menos de ~300 m
miss = J.sector_id.isna()
if miss.any():
    mm = set(P.loc[miss, 'codigoMunicipioCompleto'])
    Ssub = S[S.sector_id.str[:5].isin(mm)].copy(); Ssub['geometry'] = Ssub.geometry.simplify(0.0005)
    nn = gpd.sjoin_nearest(P.loc[miss].to_crs(9377), Ssub.to_crs(9377), how='left', max_distance=300).drop(columns='index_right')
    nn = nn[~nn.index.duplicated(keep='first')]
    for c in S.columns.drop('geometry'): J.loc[nn.index, c] = nn[c]
OUTC = pd.DataFrame(dict(
    puesto_id=J.codigoPuesto, codigo_divipola=J.codigoMunicipioCompleto, departamento_id=J.codigoMunicipioCompleto.str[:2],
    nombre_puesto=J.nombrePuesto, direccion=J.direccionPuesto, comuna_localidad=J.comuna_localidad.fillna('').str.replace(r'^\d+', '', regex=True).str.strip(),
    categoria=J.categoria, es_puesto_censo=J.es_puesto_censo, lon=J.geometry.x.round(5), lat=J.geometry.y.round(5),
    potencial_2026=J.potencial, mujeres=J.mujeres, hombres=J.hombres, participacion_senado26=J.participacion_senado26,
    ganador_senado26=J.ganador_senado26, pct_ganador_senado26=J.pct_ganador_senado26, ganador_camara26=J.ganador_camara26, pct_ganador_camara26=J.pct_ganador_camara26))
for c in S.columns.drop('geometry'): OUTC[c] = J[c].values
OUTC['nombre_municipio'] = OUTC.codigo_divipola.map(pd.read_csv(os.path.join(CLEAN, 'dim_municipios.csv'), dtype={'codigo_divipola': str}).set_index('codigo_divipola').nombre_municipio)
OUTC['fuente_id'] = 'F-ESRI-2026;F-ESRI-SECT'
OUTC.to_csv(os.path.join(CLEAN, 'fact_puestos_2026.csv'), index=False, encoding='utf-8-sig')
print('puestos', len(OUTC), '| con sector:', OUTC.sector_id.notna().sum(), f'({OUTC.sector_id.notna().mean():.1%})')
print(OUTC.groupby('sector_estrato_predominante').size().to_string())
# lectura rápida: ganador del Senado por estrato del entorno (puestos urbanos)
u = OUTC[(OUTC.categoria == 'Urbano') & ~OUTC.es_puesto_censo]
print(pd.crosstab(u.sector_estrato_predominante, u.ganador_senado26, normalize='index').round(2)[['Pacto Histórico', 'Centro Democrático']].to_string())
