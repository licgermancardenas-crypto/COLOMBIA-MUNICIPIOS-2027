"""ATLAS COLOMBIA 2027 – Paso 10: concejos y asambleas 2003-2019 (CEDAE), agregados por organización.

En las corporaciones casi todos los partidos van con lista propia, así que miden mejor la fuerza real de cada partido
en un municipio que la alcaldía (donde muchas candidaturas van en coalición).
Salidas en data/clean/: fact_resultados_concejo.csv, fact_resultados_asamblea.csv (por municipio × organización × año)
y fact_concejo_resumen.csv (una fila por municipio con el concejo 2019 y su evolución).
"""
import os
import numpy as np, pandas as pd
from common import *
from maps_common import lab as lab_f

mun = pd.read_csv(os.path.join(CLEAN, 'dim_municipios.csv'), dtype={'codigo_divipola': str, 'departamento_id': str})
NAME = dict(zip(mun.codigo_divipola, mun.nombre_municipio))
COLS = ['codmpio', 'codigo_partido', 'codigo_lista', 'primer_apellido', 'nombres', 'votos', 'curules']
YEARS = [2003, 2007, 2011, 2015, 2019]

def read(f):
    return pd.read_csv(f, usecols=COLS, encoding='utf-8', encoding_errors='replace', low_memory=False)
# nombres de organización por código: filas de voto por la lista (codigo_lista 0) de concejo y asamblea
code_name = {}
for y in YEARS[::-1]:
    for corp in ('concejo', 'asamblea'):
        c = read(os.path.join(RAW, f'{y}_{corp}.csv'))
        c = c[(c.codigo_lista == 0) & c.primer_apellido.isna() & c.codigo_partido.notna() & c.nombres.notna()]
        for k, v in c.groupby('codigo_partido').nombres.agg(lambda s: s.value_counts().index[0]).items():
            code_name.setdefault(int(k), v)
print('códigos con nombre:', len(code_name))

out = {}
for corp in ('concejo', 'asamblea'):
    parts = []
    for y in YEARS:
        d = read(os.path.join(RAW, f'{y}_{corp}.csv'))
        d['codigo_divipola'] = d.codmpio.astype(int).astype(str).str.zfill(5)
        esp = d.codigo_partido.isna()
        blanco = d[esp & d.primer_apellido.astype(str).str.upper().str.contains('BLANCO')].groupby('codigo_divipola').votos.sum()
        org = d[~esp].groupby(['codigo_divipola', 'codigo_partido'], as_index=False).agg(votos=('votos', 'sum'), curules=('curules', 'sum'))
        org['anio'] = y
        org['validos'] = org.codigo_divipola.map(org.groupby('codigo_divipola').votos.sum() + blanco.reindex(org.codigo_divipola.unique()).fillna(0))
        parts.append(org)
    R = pd.concat(parts, ignore_index=True)
    R['codigo_partido'] = R.codigo_partido.astype(int)
    R['organizacion'] = R.codigo_partido.map(code_name).fillna('SIN NOMBRE EN FUENTE (código ' + R.codigo_partido.astype(str) + ')')
    R['fuerza'] = R.organizacion.map(fuerza)
    R['porcentaje'] = (R.votos / R.validos).round(4)
    R['departamento_id'] = R.codigo_divipola.str[:2]
    R['nombre_municipio'] = R.codigo_divipola.map(NAME).fillna('(código no vigente)')
    R['dignidad'] = {'concejo': 'CON', 'asamblea': 'ASA'}[corp]
    R['fuente_id'] = 'F-CEDAE'
    R = R.sort_values(['anio', 'codigo_divipola', 'votos'], ascending=[True, True, False])
    R.to_csv(os.path.join(CLEAN, f'fact_resultados_{corp}.csv'), index=False, encoding='utf-8-sig')
    out[corp] = R
    print(corp, len(R), 'filas; sin nombre:', f"{R.organizacion.str.startswith('SIN NOMBRE').mean():.1%}",
          '| curules 2019 Medellín:', int(R[(R.anio == 2019) & (R.codigo_divipola == '05001')].curules.sum()))

# resumen por municipio: concejo 2019 (+ 2015 para variación) por fuerza canónica
C = out['concejo']
PL = lambda f: f not in ('COALICION', 'GSC', 'OTRA_LOCAL')
def resumen(y):
    x = C[C.anio == y]
    f = x.groupby(['codigo_divipola', 'fuerza']).agg(votos=('votos', 'sum'), curules=('curules', 'sum')).reset_index()
    f = f.join(x.groupby('codigo_divipola').validos.first(), on='codigo_divipola'); f['pct'] = f.votos / f.validos
    return f
f19, f15 = resumen(2019), resumen(2015)
rows = []
for c, g in f19.groupby('codigo_divipola'):
    g = g.sort_values('votos', ascending=False)
    gp = g[g.fuerza.map(PL)]
    s = g.pct / g.pct.sum()
    prev = f15[f15.codigo_divipola == c].set_index('fuerza').pct
    top = gp.iloc[0] if len(gp) else None
    rows.append(dict(
        codigo_divipola=c, nombre_municipio=NAME.get(c, '(código no vigente)'), departamento_id=c[:2],
        concejo19_primera_fuerza=top.fuerza if top is not None else None, concejo19_pct_primera=round(top.pct, 4) if top is not None else None,
        concejo19_curules_primera=int(top.curules) if top is not None else None, concejo19_curules_total=int(g.curules.sum()),
        concejo19_top3=' · '.join(f'{lab_f(r.fuerza)} {r.pct:.0%} ({int(r.curules)})' for r in gp.head(3).itertuples()),
        concejo19_curules_por_fuerza='; '.join(f'{lab_f(r.fuerza)} {int(r.curules)}' for r in g[g.curules > 0].sort_values('curules', ascending=False).itertuples()),
        concejo19_nep=round(1 / (s ** 2).sum(), 2),
        concejo_var_primera_15_19_pts=round((top.pct - prev.get(top.fuerza, 0)) * 100, 2) if top is not None else None))
RS = pd.DataFrame(rows)
RS['fuente_id'] = 'F-CEDAE;F-ATLAS'
RS.to_csv(os.path.join(CLEAN, 'fact_concejo_resumen.csv'), index=False, encoding='utf-8-sig')
print('resumen concejo 2019:', len(RS), 'municipios')
print(RS.concejo19_primera_fuerza.value_counts().head(10).to_string())

# asamblea a nivel departamento: votos sumados; curules = las del municipio donde figuran todos los electos (máximo por depto)
A = out['asamblea'].copy()
A.loc[:, 'curules'] = A.curules.astype(float)
dep_rows = []
for (y, d), g in A.groupby(['anio', 'departamento_id']):
    best = g.groupby('codigo_divipola').curules.sum().idxmax()
    seats = g[g.codigo_divipola == best].groupby('codigo_partido').curules.sum()
    v = g.groupby(['codigo_partido', 'organizacion', 'fuerza'], as_index=False).votos.sum()
    v['curules_departamento'] = v.codigo_partido.map(seats).fillna(0).astype(int)
    v['validos_departamento'] = g.groupby('codigo_divipola').validos.first().sum()
    v['porcentaje'] = (v.votos / v.validos_departamento).round(4)
    v['anio'], v['departamento_id'] = y, d
    dep_rows.append(v)
AD = pd.concat(dep_rows, ignore_index=True).sort_values(['anio', 'departamento_id', 'votos'], ascending=[True, True, False])
AD['fuente_id'] = 'F-CEDAE;F-ATLAS'
AD.to_csv(os.path.join(CLEAN, 'fact_asamblea_departamento.csv'), index=False, encoding='utf-8-sig')
A = A.drop(columns='curules'); A.to_csv(os.path.join(CLEAN, 'fact_resultados_asamblea.csv'), index=False, encoding='utf-8-sig')
print('asamblea por departamento:', len(AD), 'filas; curules Antioquia 2019:', int(AD[(AD.anio == 2019) & (AD.departamento_id == '05')].curules_departamento.sum()))
