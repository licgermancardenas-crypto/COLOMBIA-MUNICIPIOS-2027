"""ATLAS COLOMBIA 2027 – Paso 2a: archivo TÉCNICO (todas las tablas) + entregables auxiliares.

entregables/BASE_DATOS_ATLAS_COLOMBIA_2027.xlsx  · tablas completas con nombres técnicos (los mismos del SQL y los CSV)
entregables/DATA_DICTIONARY_ATLAS_COLOMBIA.xlsx · entregables/DATA_VALIDATION_REPORT.xlsx · CSV de catálogos y resultados
Usa xlsxwriter (bajo consumo de memoria). Uso: python etl/02a_build_tecnico.py
"""
import os, math
import numpy as np, pandas as pd, xlsxwriter
from common import *
from dictionary import D as DICT
from labels import fmt

rd = lambda n, **k: pd.read_csv(os.path.join(CLEAN, n + '.csv'), dtype={'codigo_divipola': str, 'departamento_id': str, 'capital_divipola': str,
                                                                          'cod_divipola': str, 'puesto_id': str, 'sector_id': str, 'mpio': str}, low_memory=False, **k)
T = {n: rd(n) for n in ('dim_municipios', 'dim_departamentos', 'alcaldes_2024_2027', 'gobernadores_2024_2027', 'dim_partidos', 'dim_movimientos_coaliciones_gsc',
                        'fact_coaliciones', 'dim_elecciones', 'fact_resultados_alcaldia', 'fact_resultados_gobernacion', 'fact_resultados_concejo',
                        'fact_concejo_resumen', 'fact_asamblea_departamento', 'fact_presidenciales', 'fact_voto_nacional', 'fact_puestos_2026',
                        'fact_participacion', 'fact_indicadores_alcaldia', 'fact_bastiones_alcaldia', 'fact_pronosticos', 'modelo_base_calibracion', 'prospectos_2027')}
FUE = pd.read_csv(os.path.join(ROOT, 'etl', 'manual', 'fuentes.csv'), dtype=str)
NEWS = pd.read_csv(os.path.join(ROOT, 'etl', 'manual', 'noticias_2027.csv'), dtype=str)
mun = T['dim_municipios']

# ---------------------------------------------------------------- controles de calidad
chk = []
def add(control, total, ok, nivel, detalle):
    chk.append(dict(control=control, registros=int(total), correctos=int(ok), pendientes_o_errores=int(total - ok), pct_ok=(ok / total if total else None), nivel=nivel, detalle=detalle))
codes = set(mun.codigo_divipola); RA, RG = T['fact_resultados_alcaldia'], T['fact_resultados_gobernacion']
eleg = mun[mun.elige_alcalde == 'Sí']
add('Municipios que eligen alcalde con alcalde 2023 identificado', len(eleg), eleg.alcalde_actual.notna().sum(), 'Advertencia',
    'Faltan: ' + ', '.join(eleg[eleg.alcalde_actual.isna()].nombre_municipio.head(30)) + '.')
add('Resultados de alcaldía con código DIVIPOLA vigente', len(RA), RA.codigo_divipola.isin(codes).sum(), 'Advertencia', 'Los no vigentes son municipios suprimidos o recodificados.')
ids = pd.concat([RA.resultado_id, RG.resultado_id])
add('resultado_id sin duplicados (alcaldía + gobernación)', len(ids), len(ids) - ids.duplicated().sum(), 'Error', 'Debe ser 0 duplicados.')
s = RA[RA.anio < 2023].groupby(['anio', 'codigo_divipola']).agg(sv=('votos', 'sum'), vv=('votos_validos', 'first'))
add('Alcaldía 2003-2019: suma de candidatos ≤ válidos', len(s), (s.sv <= s.vv).sum(), 'Error', 'válidos = candidatos + blanco.')
for y in (2003, 2007, 2011, 2015, 2019):
    d = RA[RA.anio == y]; add(f'Alcaldía {y}: organización identificada por nombre', len(d), (~d.organizacion.str.startswith('SIN NOMBRE')).sum(), 'Advertencia',
                               'Nombre inferido de las listas de concejo y asamblea con el mismo código, y de Esri 2019.')
d23 = RA[RA.anio == 2023]
add('Alcaldía 2023: sólo el ganador es confiable', len(d23), int(d23.ganador.sum()), 'Advertencia', 'El 2.º/3.º de la fuente Esri no es confiable; no hay márgenes 2023. Pendiente: escrutinio oficial.')
C = T['fact_resultados_concejo']
add('Concejos 2003-2019: organización identificada', len(C), (~C.organizacion.str.startswith('SIN NOMBRE')).sum(), 'Advertencia', 'CEDAE.')
VN = T['fact_voto_nacional']
add('Presidencial 2026 asignada a municipio DIVIPOLA', len(eleg), eleg.codigo_divipola.isin(VN[VN.pres26_2v_izq.notna()].codigo_divipola).sum(), 'Advertencia',
    'Código asignado por ubicación (o por nombre como respaldo).')
PU = T['fact_puestos_2026']
add('Puestos 2026 con sector censal asignado', len(PU), PU.sector_id.notna().sum(), 'Advertencia', 'Perfil = sector censal 2018 donde está el puesto (entorno, no votantes).')
P = T['prospectos_2027']
add('Actores 2027 vinculados a un territorio existente', len(P), P.cod_divipola.isin(codes | set(mun.departamento_id)).sum(), 'Error', 'Código de 5 (municipio) o 2 (departamento) dígitos.')
add('Fuentes con fecha de consulta', len(FUE), FUE.fecha_consulta.notna().sum(), 'Advertencia', '')
add('Encuestas registradas', 1, 0, 'Pendiente', 'Sin encuestas con ficha técnica verificada.')
add('Resultados mesa a mesa / escrutinio 2023', 1, 0, 'Pendiente', 'La Registraduría bloquea la descarga desde fuera de Colombia; requiere descarga manual.')
CHK = pd.DataFrame(chk); CHK.to_csv(os.path.join(CLEAN, 'calidad_controles.csv'), index=False, encoding='utf-8-sig')

# ---------------------------------------------------------------- historia (ancho)
I = T['fact_indicadores_alcaldia']
H = mun[['codigo_divipola', 'nombre_municipio', 'nombre_departamento']].set_index('codigo_divipola')
for y in (2003, 2007, 2011, 2015, 2019, 2023):
    x = I[I.anio == y].set_index('codigo_divipola')
    H[f'ganador_{y}'] = x.organizacion_ganadora; H[f'fuerza_{y}'] = x.fuerza_ganadora
    if y < 2023: H[f'margen_{y}'] = x.margen_pts; H[f'participacion_{y}'] = x.participacion
H = H.reset_index()

SHEETS = [  # (hoja, df, descripción)
    ('MUNICIPIOS', mun, 'Catálogo maestro DIVIPOLA con territorio, poder local y estado de la información'),
    ('DEPARTAMENTOS', T['dim_departamentos'], '32 departamentos + Bogotá D.C.'),
    ('ALCALDES', T['alcaldes_2024_2027'], 'Alcaldes electos 2023'), ('GOBERNADORES', T['gobernadores_2024_2027'], 'Gobernadores electos 2023'),
    ('PARTIDOS', T['dim_partidos'], 'Partidos nacionales: estado legal 2026 y victorias'),
    ('MOVIMIENTOS', T['dim_movimientos_coaliciones_gsc'], 'Coaliciones, GSC y organizaciones locales'), ('COALICIONES', T['fact_coaliciones'], 'Coaliciones 2023 e integrantes'),
    ('ELECCIONES', T['dim_elecciones'], 'Elecciones 2003-2027'),
    ('ALCALDIA VOTOS', RA, 'Alcaldía por candidato 2003-2023'), ('GOBERNACION VOTOS', RG, 'Gobernación por candidato 2003-2023'),
    ('CONCEJO VOTOS', C, 'Concejo por organización 2003-2019 (votos y curules)'), ('CONCEJO RESUMEN', T['fact_concejo_resumen'], 'Concejo 2019 por municipio'),
    ('ASAMBLEA DEPTO', T['fact_asamblea_departamento'], 'Asamblea por organización y departamento 2003-2019'),
    ('PRESIDENCIALES', T['fact_presidenciales'], 'Presidenciales 2018, 2022, 2026 por municipio y candidato'),
    ('VOTO NACIONAL', VN, 'Resumen municipal: presidenciales y Senado/Cámara 2026'),
    ('PUESTOS 2026', PU, 'Puestos de votación 2026 con perfil del sector censal'),
    ('PARTICIPACION', T['fact_participacion'], 'Censo, votos y participación'), ('INDICADORES', I, 'Margen, NEP, volatilidad, alternancia'),
    ('HISTORIA', H, 'Ganador, fuerza, margen y participación 2003-2023 por municipio'), ('BASTIONES', T['fact_bastiones_alcaldia'], 'Bastiones por fuerza'),
    ('PRONOSTICO', T['fact_pronosticos'], 'Modelo base v0.1 (estimaciones)'), ('CALIBRACION', T['modelo_base_calibracion'], 'Calibración del modelo base'),
    ('PROSPECTOS', P, 'Actores 2027 en prensa'), ('NOTICIAS', NEWS, 'Monitoreo de novedades'),
    ('ENCUESTAS', pd.DataFrame(columns=['encuesta_id', 'ambito', 'departamento_id', 'codigo_divipola', 'empresa_encuestadora', 'fecha_inicio_campo', 'fecha_fin_campo',
                                        'fecha_publicacion', 'tamano_muestra', 'universo', 'metodologia', 'margen_error', 'nivel_confianza', 'candidato', 'partido',
                                        'intencion_voto', 'fuente', 'url', 'estado_verificacion']), 'Estructura (sin encuestas verificadas)'),
    ('MESA A MESA', pd.DataFrame(columns=['mesa_resultado_id', 'eleccion_id', 'dignidad', 'codigo_divipola', 'zona', 'puesto_codigo', 'mesa', 'candidato_id',
                                          'organizacion_id', 'votos', 'etapa_resultado', 'formulario', 'fuente_id']), 'Estructura (pendiente de carga)'),
    ('FUENTES', FUE, 'Catálogo de fuentes'), ('CALIDAD DATOS', CHK, 'Controles de calidad'),
]
path = os.path.join(OUT, 'BASE_DATOS_ATLAS_COLOMBIA_2027.xlsx')
wb = xlsxwriter.Workbook(path, {'nan_inf_to_errors': True, 'strings_to_urls': False})
F = dict(title=wb.add_format({'bold': True, 'font_size': 15, 'font_color': 'white', 'bg_color': '#1F3864', 'font_name': 'Arial'}),
         sub=wb.add_format({'italic': True, 'font_size': 9, 'font_color': '#404040', 'font_name': 'Arial'}),
         link=wb.add_format({'font_color': '#0563C1', 'underline': 1, 'font_name': 'Arial', 'font_size': 10}),
         base=wb.add_format({'font_name': 'Arial', 'font_size': 9}))
NUM = {}
def nf(f):
    if f not in NUM: NUM[f] = wb.add_format({'num_format': f, 'font_name': 'Arial', 'font_size': 9})
    return NUM[f]
idx = wb.add_worksheet('INDICE')
idx.hide_gridlines(2); idx.set_column(0, 0, 3); idx.set_column(1, 1, 26); idx.set_column(2, 2, 80)
idx.merge_range(0, 0, 0, 3, 'ATLAS COLOMBIA 2027 · Base de datos técnica', F['title'])
idx.write(1, 1, f'Tablas completas con nombres técnicos (iguales a los CSV y al esquema SQL). Corte {FECHA_CORTE}. Para leer y analizar, usá BASE_MAESTRA_ATLAS_COLOMBIA_2027.xlsx.', F['sub'])
def clean_val(v):
    if v is None: return None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)): return None
    if isinstance(v, (np.integer,)): return int(v)
    if isinstance(v, (np.floating,)): return None if np.isnan(v) else float(v)
    if isinstance(v, (np.bool_, bool)): return bool(v)
    return v
for i, (name, df, desc) in enumerate(SHEETS, start=3):
    idx.write_url(i, 1, f"internal:'{name}'!A1", F['link'], name); idx.write(i, 2, f'{desc} · {len(df):,} filas'.replace(',', '.'), F['base'])
    ws = wb.add_worksheet(name)
    ws.write(0, 0, f'{name} · {desc}', F['title']); ws.write_url(0, max(len(df.columns), 6) + 1, "internal:'INDICE'!A1", F['link'], '← ÍNDICE')
    cols = list(df.columns)
    data = [[clean_val(v) for v in row] for row in df.astype(object).itertuples(index=False, name=None)]
    if not data: data = [[None] * len(cols)]
    tname = 't' + ''.join(ch for ch in name.title() if ch.isalnum())
    ws.add_table(2, 0, 2 + len(data), len(cols) - 1, dict(name=tname, data=data, style='Table Style Medium 2',
                 columns=[dict(header=c, format=nf(fmt(c)) if fmt(c) else F['base']) for c in cols]))
    for j, c in enumerate(cols):
        sample = df[c].dropna().astype(str).str.len()
        ws.set_column(j, j, min(max(len(c) + 2, int(sample.quantile(.9)) + 2 if len(sample) else 10, 9), 45))
    ws.freeze_panes(3, 2 if len(cols) > 6 else 0)
    del data
wb.close()
print('OK', path, round(os.path.getsize(path) / 1e6, 1), 'MB')

# ---------------------------------------------------------------- entregables auxiliares
rows = []
for name, df, _ in SHEETS:
    for c in df.columns: rows.append((name, c, DICT.get(c, ''), fmt(c) or 'texto'))
DDF = pd.DataFrame(rows, columns=['hoja', 'columna', 'descripcion', 'formato'])
with pd.ExcelWriter(os.path.join(OUT, 'DATA_DICTIONARY_ATLAS_COLOMBIA.xlsx')) as xw:
    DDF.to_excel(xw, sheet_name='DICCIONARIO', index=False)
    pd.DataFrame([(n, d, len(df)) for n, df, d in SHEETS], columns=['hoja', 'descripcion', 'filas']).to_excel(xw, sheet_name='HOJAS', index=False)
with pd.ExcelWriter(os.path.join(OUT, 'DATA_VALIDATION_REPORT.xlsx')) as xw:
    CHK.to_excel(xw, sheet_name='CONTROLES', index=False)
    pd.DataFrame(dict(resumen=['Controles', 'Con errores', 'Advertencias con pendientes', 'Pendientes', 'Fuentes', 'Corte'],
                      valor=[len(CHK), int(((CHK.nivel == 'Error') & (CHK.pendientes_o_errores > 0)).sum()), int(((CHK.nivel == 'Advertencia') & (CHK.pendientes_o_errores > 0)).sum()),
                             int((CHK.nivel == 'Pendiente').sum()), len(FUE), FECHA_CORTE])).to_excel(xw, sheet_name='RESUMEN', index=False)
mun.to_csv(os.path.join(OUT, 'CATALOGOS_DIVIPOLA.csv'), index=False, encoding='utf-8-sig')
pd.concat([T['dim_partidos'].assign(nivel_catalogo='Partido nacional'), T['dim_movimientos_coaliciones_gsc'].assign(nivel_catalogo='Coalición/GSC/local')],
          ignore_index=True).to_csv(os.path.join(OUT, 'CATALOGOS_POLITICOS.csv'), index=False, encoding='utf-8-sig')
pd.concat([RA, RG], ignore_index=True).to_csv(os.path.join(OUT, 'RESULTADOS_HISTORICOS.csv'), index=False, encoding='utf-8-sig')
C.to_csv(os.path.join(OUT, 'RESULTADOS_CONCEJOS_2003_2019.csv'), index=False, encoding='utf-8-sig')
T['fact_presidenciales'].to_csv(os.path.join(OUT, 'RESULTADOS_PRESIDENCIALES_2018_2026.csv'), index=False, encoding='utf-8-sig')
PU.to_csv(os.path.join(OUT, 'PUESTOS_VOTACION_2026.csv'), index=False, encoding='utf-8-sig')
print('Auxiliares OK; controles con error:', int(((CHK.nivel == 'Error') & (CHK.pendientes_o_errores > 0)).sum()))
