"""ATLAS COLOMBIA 2027 – Paso 2b: Excel EJECUTIVO (BASE_MAESTRA_ATLAS_COLOMBIA_2027.xlsx).

Pocas hojas, encabezados legibles, barra de navegación en cada hoja y foco en la lectura política:
INICIO · DASHBOARD · FICHA · EN JUEGO 2027 · MUNICIPIOS · DEPARTAMENTOS · FUERZAS · ACTORES 2027 · SIMULADOR · 5 MAPAS · LEEME
Hojas ocultas: _LISTAS (catálogos y umbrales), _DATOS (tablas para las fórmulas), GEO FICHA (mapa de la FICHA).
Las tablas completas están en BASE_DATOS_ATLAS_COLOMBIA_2027.xlsx (02a). Después correr 03_maps_xml.py.
"""
import os, math, datetime as dt
import numpy as np, pandas as pd, geopandas as gpd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule, DataBarRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference, Series
from openpyxl.chart.marker import Marker
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter as CL
from common import *
from labels import lab, fmt
from maps_common import enrich, maps_spec, lab as labF

NAVY, TEAL, ORANGE, GREY, WHITE = '1F3864', '00695C', 'ED7D31', 'F2F2F2', 'FFFFFF'
RED, AMBER, GREEN = 'F8CBAD', 'FFE699', 'C6EFCE'
FONT = 'Arial'; thin = Side(style='thin', color='D9D9D9')
rd = lambda n: pd.read_csv(os.path.join(CLEAN, n + '.csv'), dtype={'codigo_divipola': str, 'departamento_id': str, 'capital_divipola': str, 'cod_divipola': str}, low_memory=False)
mun, dep, BAS, GOB, ALC, IND, RA = (rd(n) for n in ('dim_municipios', 'dim_departamentos', 'fact_bastiones_alcaldia', 'gobernadores_2024_2027', 'alcaldes_2024_2027',
                                                     'fact_indicadores_alcaldia', 'fact_resultados_alcaldia'))
VN, CR, CON, ASA, FC, PROS, PU = (rd(n) for n in ('fact_voto_nacional', 'fact_concejo_resumen', 'fact_resultados_concejo', 'fact_asamblea_departamento',
                                                   'fact_pronosticos', 'prospectos_2027', 'fact_puestos_2026'))
NEWS = pd.read_csv(os.path.join(ROOT, 'etl', 'manual', 'noticias_2027.csv'), dtype=str).fillna('')
FUE = pd.read_csv(os.path.join(ROOT, 'etl', 'manual', 'fuentes.csv'), dtype=str)

# =============================================================== DATOS ENRIQUECIDOS POR MUNICIPIO
M = enrich(mun, BAS)
M = M.merge(VN.drop(columns=['nombre_municipio', 'departamento_id', 'nombre_departamento', 'fuente_id']), on='codigo_divipola', how='left')
M = M.merge(CR[['codigo_divipola', 'concejo19_primera_fuerza', 'concejo19_pct_primera', 'concejo19_top3', 'concejo19_curules_por_fuerza', 'concejo19_nep']], on='codigo_divipola', how='left')
M['probabilidad_retencion_fuerza'] = M.codigo_divipola.map(FC.set_index('codigo_divipola').probabilidad_retencion_fuerza)
M['integrantes_coalicion'] = M.codigo_divipola.map(ALC.set_index('codigo_divipola').integrantes_coalicion)
M['municipio_clave'] = M.nombre_municipio + ' · ' + M.nombre_departamento
def respaldo(r):
    if isinstance(r.integrantes_coalicion, str) and r.integrantes_coalicion.strip():
        return 'Coalición: ' + r.integrantes_coalicion.replace(' ; ', ', ')
    if isinstance(r.fuerza_gobernante, str) and r.fuerza_gobernante not in ('COALICION', 'GSC', 'OTRA_LOCAL'):
        return 'Aval de ' + labF(r.fuerza_gobernante)
    if isinstance(r.fuerza_gobernante, str):
        return 'Sin documentar' + (f' · en el concejo 2019 lideró {labF(r.concejo19_primera_fuerza)}' if isinstance(r.concejo19_primera_fuerza, str) else '')
    return ''
M['respaldo_partidario'] = M.apply(respaldo, axis=1)
# Índice de disputa 2027 (0-100): 50 % margen 2019 estrecho + 30 % municipio partido en la presidencial 2026 + 20 % cambio de fuerza 2019→2023
comp = (1 - M.margen_2019_pts.clip(0, 30) / 30).fillna(0.5)
bloque = (1 - (M.pres26_2v_izq - .5).abs() / .25).clip(0, 1).fillna(0.5)
cambio = M.cambio_2019_2023.map({'Sí': 1.0, 'No': 0.0}).fillna(0.5)
M['indice_disputa'] = (100 * (.5 * comp + .3 * bloque + .2 * cambio)).round(0)
M.loc[M.elige_alcalde != 'Sí', 'indice_disputa'] = np.nan
def lectura(r):
    if r.elige_alcalde != 'Sí': return 'No elige alcalde.'
    p = []
    if isinstance(r.alcalde_actual, str): p.append(f'Gobierna {labF(r.fuerza_gobernante) if isinstance(r.fuerza_gobernante, str) else "s/d"} ({r.alcalde_actual}).')
    if isinstance(r.concejo19_primera_fuerza, str): p.append(f'En el concejo 2019 la primera fuerza fue {labF(r.concejo19_primera_fuerza)} ({r.concejo19_pct_primera:.0%}).')
    if pd.notna(r.margen_2019_pts): p.append(f'Alcaldía 2019 ganada por {r.margen_2019_pts:.1f} pts.'.replace('.', ',', 1).replace(' pts,', ' pts.'))
    if pd.notna(r.pres26_2v_izq):
        w = 'De la Espriella' if r.pres26_2v_izq < .5 else 'Cepeda'
        p.append(f'Presidencial 2026: ganó {w} ({max(r.pres26_2v_izq, 1 - r.pres26_2v_izq):.0%}).')
    if isinstance(r.senado26_ganador, str): p.append(f'Senado 2026: {r.senado26_ganador}.')
    p.append(f'Clasificación: {r.swing.lower()}.')
    return ' '.join(p)
M['lectura'] = M.apply(lectura, axis=1)
M.to_csv(os.path.join(CLEAN, 'municipios_enriquecido.csv'), index=False, encoding='utf-8-sig')

# =============================================================== WORKBOOK Y ESTILO
wb = Workbook(); wb.remove(wb.active)
VIS = ['INICIO', 'DASHBOARD', 'FICHA', 'EN JUEGO 2027', 'MUNICIPIOS', 'DEPARTAMENTOS', 'FUERZAS', 'ACTORES 2027', 'SIMULADOR',
       'MAPA POLÍTICO', 'MAPA GOBERNACIONES', 'MAPA SWING', 'MAPA BASTIONES', 'MAPA TERRITORIO', 'LEEME']
HID = ['_LISTAS', '_DATOS', 'GEO FICHA']
NAV = [('INICIO', 'INICIO'), ('DASHBOARD', 'DASHBOARD'), ('FICHA', 'FICHA'), ('EN JUEGO 2027', 'EN JUEGO'), ('MUNICIPIOS', 'MUNICIPIOS'),
       ('DEPARTAMENTOS', 'DEPTOS'), ('FUERZAS', 'FUERZAS'), ('ACTORES 2027', 'ACTORES'), ('SIMULADOR', 'SIMULADOR'), ('MAPA POLÍTICO', 'MAPAS'), ('LEEME', 'LEEME')]
WS = {}
for n in VIS + HID:
    ws = wb.create_sheet(n); WS[n] = ws; ws.sheet_view.showGridLines = False; ws.sheet_view.zoomScale = 90
    ws.sheet_properties.tabColor = ORANGE if n in ('INICIO', 'DASHBOARD', 'FICHA', 'EN JUEGO 2027') else ('C55A11' if n.startswith('MAPA') else NAVY)
for n in HID: WS[n].sheet_state = 'hidden'

def header(ws, title, sub, ncols=14):
    ws['A1'] = title; ws['A1'].font = Font(name=FONT, size=16, bold=True, color=WHITE)
    for c in range(1, max(ncols, 12) + 1): ws.cell(1, c).fill = PatternFill('solid', fgColor=NAVY)
    ws.row_dimensions[1].height = 30
    ws['A2'] = sub; ws['A2'].font = Font(name=FONT, size=9, italic=True, color='404040')
    for k, (target, label) in enumerate(NAV, start=1):
        c = ws.cell(3, k, label); c.hyperlink = f"#'{target}'!A1"
        cur = target == ws.title or (label == 'MAPAS' and ws.title.startswith('MAPA'))
        c.fill = PatternFill('solid', fgColor=ORANGE if cur else TEAL); c.font = Font(name=FONT, size=8, bold=True, color=WHITE)
        c.alignment = Alignment(horizontal='center', vertical='center'); c.border = Border(left=Side(style='thin', color=WHITE), right=Side(style='thin', color=WHITE))
    ws.row_dimensions[3].height = 20

def table(ws, df, name, row=5, col=1, labels=True, style='TableStyleMedium2', widths=None, freeze=True, hdr_h=34):
    cols = list(df.columns)
    for j, c in enumerate(cols):
        cell = ws.cell(row, col + j, lab(c) if labels else c); cell.font = Font(name=FONT, bold=True, color=WHITE, size=9)
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    vals = df.astype(object).to_numpy()
    for i, r in enumerate(vals, start=1):
        for j, v in enumerate(r):
            if v is None or (isinstance(v, float) and math.isnan(v)): v = None
            elif isinstance(v, np.integer): v = int(v)
            elif isinstance(v, np.floating): v = float(v)
            elif isinstance(v, np.bool_): v = bool(v)
            ws.cell(row + i, col + j, v)
    last = row + max(len(df), 1)
    t = Table(displayName=name, ref=f'{CL(col)}{row}:{CL(col + len(cols) - 1)}{last}'); t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(t)
    for j, c in enumerate(cols):
        f = fmt(c)
        if f:
            for r in range(row + 1, last + 1): ws.cell(r, col + j).number_format = f
        q = df[c].dropna().astype(str).str.len().quantile(.85) if df[c].notna().any() else 8
        hl = len(lab(c) if labels else c)
        ws.column_dimensions[CL(col + j)].width = (widths or {}).get(c) or min(max(min(hl, 16) + 2, int(q) + 2, 9), 48)
    ws.row_dimensions[row].height = hdr_h
    if freeze and ws.freeze_panes is None: ws.freeze_panes = ws.cell(row + 1, col + 2)
    return last, {c: CL(col + j) for j, c in enumerate(cols)}

def card(ws, r, c, label, formula, fmt_='#,##0', color=NAVY, w=2):
    ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + w - 1)
    ws.merge_cells(start_row=r + 1, start_column=c, end_row=r + 1, end_column=c + w - 1)
    a = ws.cell(r, c, label); a.font = Font(name=FONT, size=9, color='595959'); a.alignment = Alignment(horizontal='center')
    b = ws.cell(r + 1, c, formula); b.font = Font(name=FONT, size=22, bold=True, color=color); b.number_format = fmt_; b.alignment = Alignment(horizontal='center')
    for rr in (r, r + 1):
        for cc in range(c, c + w):
            ws.cell(rr, cc).fill = PatternFill('solid', fgColor=GREY)
    ws.row_dimensions[r + 1].height = 34

def note(ws, cell, text, merge_to=None, color=AMBER):
    ws[cell] = text; ws[cell].font = Font(name=FONT, size=9, color='5A4500'); ws[cell].fill = PatternFill('solid', fgColor=color)
    ws[cell].alignment = Alignment(wrap_text=True, vertical='center')
    if merge_to: ws.merge_cells(f'{cell}:{merge_to}'); ws.row_dimensions[ws[cell].row].height = 30

# =============================================================== _LISTAS (catálogos y umbrales)
ws = WS['_LISTAS']
CATS = {'estado_candidatura': ['Actor político identificado', 'Aspirante', 'Precandidato', 'Candidato anunciado', 'Candidato inscrito', 'Candidato en firme', 'Candidato revocado', 'Candidato retirado'],
        'categoria_noticia': ['Candidaturas', 'Avales', 'Coaliciones', 'Alianzas', 'Rupturas políticas', 'Campaña', 'Encuestas', 'Debates', 'Decisiones del CNE', 'Decisiones judiciales', 'Gestión municipal', 'Conflictos políticos'],
        'estado_verificacion': ['Confirmada (fuente oficial)', 'Información periodística', 'Declaración', 'Rumor', 'Por verificar'],
        'fuerza': sorted(set(IND.fuerza_ganadora.dropna())) + ['TODAS'], 'region': list(REGIONES)}
for j, (k, vals) in enumerate(CATS.items(), start=1):
    ws.cell(1, j, k)
    for i, v in enumerate(vals, start=2): ws.cell(i, j, v)
    wb.defined_names[f'L_{k}'] = DefinedName(f'L_{k}', attr_text=f"_LISTAS!${CL(j)}$2:${CL(j)}${1 + len(vals)}")
def dv(ws, rng, name):
    d = DataValidation(type='list', formula1=f'L_{name}', allow_blank=True); ws.add_data_validation(d); d.add(rng)

# =============================================================== _DATOS (tablas técnicas para fórmulas de FICHA y DASHBOARD)
ws = WS['_DATOS']
DM = M[['codigo_divipola', 'municipio_clave', 'nombre_municipio', 'nombre_departamento', 'departamento_id', 'region', 'tipo_entidad_territorial', 'elige_alcalde',
        'pob_tot_2026', 'pct_rural_2026', 'densidad_2026', 'ipm_2018', 'nbi_2018', 'mdm_grupo_2020', 'censo_electoral_2019', 'participacion_alc_2019',
        'alcalde_actual', 'partido_gobernante', 'fuerza_gobernante', 'respaldo_partidario', 'votos_ganador_2023', 'pct_ganador_2023', 'fuerza_2019',
        'margen_2019_pts', 'swing', 'clasificacion_bastion', 'fuerza_dominante', 'probabilidad_retencion_fuerza', 'indice_disputa', 'actores_2027_identificados',
        'concejo19_primera_fuerza', 'concejo19_pct_primera', 'concejo19_nep', 'pres26_2v_ganador', 'pres26_2v_izq', 'pres26_2v_margen_pts', 'pres22_2v_izq',
        'swing_izq_22_26_2v_pts', 'senado26_ganador', 'senado26_pct_ganador', 'cd_senado26_pct', 'participacion_senado26', 'potencial_2026', 'puestos_2026',
        'puestos_ganados_senado26', 'lat', 'lon', 'lectura']].copy()
D_LAST, D_C = table(ws, DM, 'dMUN', row=1, labels=False, freeze=False)
r0 = D_LAST + 3
DI = IND[['codigo_divipola', 'anio', 'ganador', 'organizacion_ganadora', 'fuerza_ganadora', 'pct_ganador', 'margen_pts', 'participacion', 'nep']].copy()
DI.insert(0, 'clave', DI.codigo_divipola + '|' + DI.anio.astype(str))
I_LAST, _ = table(ws, DI, 'dIND', row=r0, labels=False, freeze=False); r0 = I_LAST + 3
DC = CON[CON.anio == 2019].copy(); DC['k'] = DC.groupby('codigo_divipola').votos.rank(ascending=False, method='first').astype(int)
DC = DC[DC.k <= 8]; DC.insert(0, 'clave', DC.codigo_divipola + '|' + DC.k.astype(str))
DC = DC[['clave', 'codigo_divipola', 'organizacion', 'fuerza', 'votos', 'porcentaje', 'curules']]
C_LAST, _ = table(ws, DC, 'dCON', row=r0, labels=False, freeze=False); r0 = C_LAST + 3
DP = PROS.copy(); DP['clave'] = DP.cod_divipola + '|' + (DP.groupby('cod_divipola').cumcount() + 1).astype(str)
DP = DP[['clave', 'cod_divipola', 'nombre', 'dignidad', 'partido_mencionado', 'estado', 'fuente_id']]
P_LAST, _ = table(ws, DP, 'dPROS', row=r0, labels=False, freeze=False); r0 = P_LAST + 3
DG = GOB[['departamento_id', 'nombre_completo', 'partido_o_coalicion', 'fuerza']].copy()
G_LAST, _ = table(ws, DG, 'dGOB', row=r0, labels=False, freeze=False)

# =============================================================== FICHA
from openpyxl.chart import ScatterChart
ws = WS['FICHA']; header(ws, 'FICHA · Municipio', 'Elegí un municipio en la celda amarilla (NOMBRE · DEPARTAMENTO). Todo se calcula solo.', 12)
ws.column_dimensions['A'].width = 2; ws.column_dimensions['B'].width = 32; ws.column_dimensions['C'].width = 60
for c_, w_ in zip('DEFGHI', [24, 30, 14, 12, 12, 10]): ws.column_dimensions[c_].width = w_
ws['B5'] = 'ELEGÍ UN MUNICIPIO ►'; ws['B5'].font = Font(name=FONT, bold=True, color=NAVY, size=11)
c = ws['C5']; c.value = 'MEDELLÍN · ANTIOQUIA'; c.fill = PatternFill('solid', fgColor='FFF2CC'); c.font = Font(name=FONT, size=15, bold=True, color=NAVY)
c.border = Border(*(Side(style='medium', color=ORANGE),) * 4); ws.row_dimensions[5].height = 28
d_ = DataValidation(type='list', formula1=f"_DATOS!${D_C['municipio_clave']}$2:${D_C['municipio_clave']}${D_LAST}", allow_blank=False)
d_.error = 'Elegí un municipio de la lista'; d_.showErrorMessage = True; ws.add_data_validation(d_); d_.add('C5')
ws['B6'] = 'Código DIVIPOLA'; ws['C6'] = '=IFERROR(INDEX(dMUN[codigo_divipola],MATCH($C$5,dMUN[municipio_clave],0)),"")'
for k in ('B6', 'C6'): ws[k].font = Font(name=FONT, size=9, color='595959')
ws['C6'].alignment = Alignment(horizontal='left')
def lk(col, tbl='dMUN', key='$C$6', keycol='codigo_divipola'):
    x = f'INDEX({tbl}[{col}],MATCH({key},{tbl}[{keycol}],0))'; return f'=IFERROR(IF({x}="","",{x}),"")'
DEPK = 'LEFT($C$6,2)'
campos = [('LECTURA POLÍTICA', None, None), ('Resumen', lk('lectura'), None), ('Índice de disputa 2027 (0-100)', lk('indice_disputa'), '0'),
          ('Competitividad / swing', lk('swing'), None),
          ('PODER LOCAL', None, None), ('Alcalde 2024-2027', lk('alcalde_actual'), None), ('Organización', lk('partido_gobernante'), None),
          ('Respaldo partidario', lk('respaldo_partidario'), None), ('% alcalde 2023', lk('pct_ganador_2023'), '0.0%'),
          ('Fuerza y margen 2019', '=IFERROR(INDEX(dMUN[fuerza_2019],MATCH($C$6,dMUN[codigo_divipola],0))&" · "&FIXED(INDEX(dMUN[margen_2019_pts],MATCH($C$6,dMUN[codigo_divipola],0)),1)&" pts","")', None),
          ('Bastión / fuerza dominante', '=IFERROR(INDEX(dMUN[clasificacion_bastion],MATCH($C$6,dMUN[codigo_divipola],0))&" · "&INDEX(dMUN[fuerza_dominante],MATCH($C$6,dMUN[codigo_divipola],0)),"")', None),
          ('P(la fuerza retiene) · modelo', lk('probabilidad_retencion_fuerza'), '0%'),
          ('Gobernador del departamento', lk('nombre_completo', 'dGOB', DEPK, 'departamento_id'), None),
          ('VOTO NACIONAL RECIENTE', None, None), ('Presidencial 2026 (2.ª vuelta)', '=IFERROR(INDEX(dMUN[pres26_2v_ganador],MATCH($C$6,dMUN[codigo_divipola],0))&" · margen "&FIXED(INDEX(dMUN[pres26_2v_margen_pts],MATCH($C$6,dMUN[codigo_divipola],0)),1)&" pts","")', None),
          ('% Cepeda 2026 / % Petro 2022', '=IFERROR(TEXT(INDEX(dMUN[pres26_2v_izq],MATCH($C$6,dMUN[codigo_divipola],0)),"0%")&" / "&TEXT(INDEX(dMUN[pres22_2v_izq],MATCH($C$6,dMUN[codigo_divipola],0)),"0%"),"")', None),
          ('Senado 2026: ganó', lk('senado26_ganador'), None), ('% Centro Democrático Senado 2026', lk('cd_senado26_pct'), '0.0%'),
          ('Participación Senado 2026', lk('participacion_senado26'), '0.0%'), ('Puestos ganados Senado 2026', lk('puestos_ganados_senado26'), None),
          ('TERRITORIO', None, None), ('Departamento · región', '=IFERROR(INDEX(dMUN[nombre_departamento],MATCH($C$6,dMUN[codigo_divipola],0))&" · "&INDEX(dMUN[region],MATCH($C$6,dMUN[codigo_divipola],0)),"")', None),
          ('Población 2026', lk('pob_tot_2026'), '#,##0'), ('Potencial electoral 2026', lk('potencial_2026'), '#,##0'), ('% rural', lk('pct_rural_2026'), '0.0%'),
          ('IPM 2018 (%)', lk('ipm_2018'), '0.0'), ('Grupo MDM 2020', lk('mdm_grupo_2020'), None), ('Actores 2027 en prensa', lk('actores_2027_identificados'), None)]
r_ = 8
for lb, f_, nf in campos:
    if f_ is None:
        ws.cell(r_, 2, lb).font = Font(name=FONT, bold=True, color=WHITE, size=9)
        for cc in (2, 3): ws.cell(r_, cc).fill = PatternFill('solid', fgColor=TEAL)
    else:
        a = ws.cell(r_, 2, lb); a.font = Font(name=FONT, bold=True, size=9); a.fill = PatternFill('solid', fgColor=GREY); a.alignment = Alignment(vertical='top', wrap_text=True)
        v = ws.cell(r_, 3, f_); v.font = Font(name=FONT, size=10); v.alignment = Alignment(wrap_text=True, vertical='top', horizontal='left')
        if nf: v.number_format = nf
        a.border = v.border = Border(bottom=thin)
        if lb == 'Resumen': ws.row_dimensions[r_].height = 62
    r_ += 1
r_ += 1; ws.cell(r_, 2, 'Enlaces').font = Font(name=FONT, bold=True, color=NAVY)
for k, f_ in enumerate([f'=HYPERLINK("{MAP_URL}/ir/"&$C$6&".html","► Abrir en el MAPA INTERACTIVO en línea (sectores censales y puestos)")',
                        '=HYPERLINK("https://news.google.com/search?q=%22"&SUBSTITUTE(INDEX(dMUN[nombre_municipio],MATCH($C$6,dMUN[codigo_divipola],0))," ","+")&"%22+alcald%C3%ADa+2027&hl=es-419&gl=CO","► Noticias en Google News")']):
    c = ws.cell(r_ + k, 3, f_); c.font = Font(name=FONT, color='0563C1', underline='single', size=9)
r_ += 4
def sec(r0, title, heads):
    ws.cell(r0, 2, title).font = Font(name=FONT, bold=True, size=12, color=NAVY)
    for j, h in enumerate(heads, start=2):
        cc = ws.cell(r0 + 1, j, h); cc.font = Font(name=FONT, bold=True, color=WHITE, size=9); cc.fill = PatternFill('solid', fgColor=NAVY)
    return r0 + 2
def IFX(expr): return f'=IFERROR(IF({expr}="","",{expr}),"")'
r0 = sec(r_, 'Historia de la alcaldía 2003-2023', ['Año', 'Ganador', 'Organización', 'Fuerza', '% ganador', 'Margen (pts)', 'Participación', 'NEP'])
for k, y in enumerate((2003, 2007, 2011, 2015, 2019, 2023)):
    rr = r0 + k; ws.cell(rr, 2, y).font = Font(name=FONT, bold=True, size=9)
    for j, col in enumerate(['ganador', 'organizacion_ganadora', 'fuerza_ganadora', 'pct_ganador', 'margen_pts', 'participacion', 'nep'], start=3):
        c = ws.cell(rr, j, IFX(f'INDEX(dIND[{col}],MATCH($C$6&"|{y}",dIND[clave],0))')); c.font = Font(name=FONT, size=9)
        c.number_format = {'pct_ganador': '0.0%', 'participacion': '0.0%', 'margen_pts': '0.0', 'nep': '0.00'}.get(col, 'General')
ws.cell(r0 + 6, 2, '2023: sólo el ganador es confiable en la fuente.').font = Font(name=FONT, italic=True, size=8, color='7F7F7F')
r0 = sec(r0 + 8, 'Concejo 2019 · organizaciones (votos y curules)', ['#', 'Organización', 'Fuerza', 'Votos', '% válidos', 'Curules'])
for k in range(1, 9):
    rr = r0 + k - 1; key = f'$C$6&"|{k}"'
    ws.cell(rr, 2, f'=IF(ISNUMBER(MATCH({key},dCON[clave],0)),{k},"")').font = Font(name=FONT, size=9)
    for j, col in enumerate(['organizacion', 'fuerza', 'votos', 'porcentaje', 'curules'], start=3):
        c = ws.cell(rr, j, IFX(f'INDEX(dCON[{col}],MATCH({key},dCON[clave],0))')); c.font = Font(name=FONT, size=9)
        c.number_format = {'votos': '#,##0', 'porcentaje': '0.0%'}.get(col, 'General')
r0 = sec(r0 + 9, 'Actores 2027 en prensa (no son candidaturas inscritas)', ['Ámbito', 'Nombre', 'Dignidad', 'Partido mencionado', 'Estado', 'Fuente'])
rr = r0
for amb, kb in (('Municipio', '$C$6'), ('Departamento', DEPK)):
    for k in range(1, 7):
        key = f'{kb}&"|{k}"'
        ws.cell(rr, 2, f'=IF(ISNUMBER(MATCH({key},dPROS[clave],0)),"{amb}","")').font = Font(name=FONT, size=9)
        for j, col in enumerate(['nombre', 'dignidad', 'partido_mencionado', 'estado', 'fuente_id'], start=3):
            ws.cell(rr, j, IFX(f'INDEX(dPROS[{col}],MATCH({key},dPROS[clave],0))')).font = Font(name=FONT, size=9)
        rr += 1
ws.freeze_panes = 'A7'

# GEO FICHA y mini-mapa
g = gpd.read_file(os.path.join(OUT, 'MUNICIPIOS_COLOMBIA_MGN_simplificado.geojson'))[['mpio', 'geometry']]
g['geometry'] = g.geometry.make_valid().buffer(0)
BBX = (-79.1, -4.3, -66.8, 12.6)
def ext(geom, tol):
    geom = geom.simplify(tol, preserve_topology=True)
    return [list(p.exterior.coords) for p in (geom.geoms if hasattr(geom, 'geoms') else [geom]) if p.geom_type == 'Polygon']
DROWS = []
for gm_ in g.assign(d=g.mpio.str[:2]).dissolve(by='d').geometry:
    for ring in ext(gm_.buffer(0.003).buffer(-0.003), 0.03):
        if min(x for x, y in ring) >= BBX[0] and len(ring) >= 4: DROWS += [(round(x, 4), round(y, 4)) for x, y in ring] + [(None, None)]
MROWS = []
for cod, gm_ in zip(g.mpio, g.geometry):
    for ring in sorted(ext(gm_, 0.006), key=len, reverse=True)[:3]:
        if min(x for x, y in ring) >= BBX[0]: MROWS += [(cod, round(x, 4), round(y, 4)) for x, y in ring] + [(cod, None, None)]
gs = WS['GEO FICHA']
gs['A1'], gs['B1'] = 'lon_depto', 'lat_depto'
for i, (x, y) in enumerate(DROWS, start=2): gs.cell(i, 1, x); gs.cell(i, 2, y)
ND = 1 + len(DROWS)
for j, h in enumerate(['codigo_divipola', 'lon', 'lat', 'lon_sel', 'lat_sel'], start=4): gs.cell(1, j, h)
for i, (c_, x, y) in enumerate(MROWS, start=2):
    gs.cell(i, 4, c_); gs.cell(i, 5, x); gs.cell(i, 6, y)
    gs.cell(i, 7, f'=IF(AND($D{i}=FICHA!$C$6,E{i}<>""),E{i},NA())'); gs.cell(i, 8, f'=IF(AND($D{i}=FICHA!$C$6,F{i}<>""),F{i},NA())')
NM = 1 + len(MROWS)
gs['J1'], gs['K1'] = 'lon_centro', 'lat_centro'
gs['J2'] = '=IFERROR(INDEX(dMUN[lon],MATCH(FICHA!$C$6,dMUN[codigo_divipola],0)),NA())'; gs['K2'] = '=IFERROR(INDEX(dMUN[lat],MATCH(FICHA!$C$6,dMUN[codigo_divipola],0)),NA())'
ch = ScatterChart(); ch.scatterStyle = 'line'; ch.legend = None; ch.title = 'Ubicación'; ch.style = 2
def ser(xc, yc, r1, r2, color, w):
    s_ = Series(Reference(gs, min_col=yc, min_row=r1, max_row=r2), Reference(gs, min_col=xc, min_row=r1, max_row=r2))
    s_.marker = Marker(symbol='none'); s_.smooth = False; s_.graphicalProperties.line.solidFill = color; s_.graphicalProperties.line.width = w; return s_
ch.series.append(ser(1, 2, 2, ND, 'A6A6A6', 6000)); ch.series.append(ser(7, 8, 2, NM, 'ED7D31', 28000))
cen = Series(Reference(gs, min_col=11, min_row=2, max_row=2), Reference(gs, min_col=10, min_row=2, max_row=2))
cen.marker = Marker(symbol='circle', size=9); cen.marker.graphicalProperties.solidFill = 'ED7D31'; cen.graphicalProperties.line.noFill = True; ch.series.append(cen)
ch.x_axis.scaling.min, ch.x_axis.scaling.max = BBX[0], BBX[2]; ch.y_axis.scaling.min, ch.y_axis.scaling.max = BBX[1], BBX[3]
ch.x_axis.delete = True; ch.y_axis.delete = True; ch.x_axis.majorGridlines = None; ch.y_axis.majorGridlines = None; ch.display_blanks = 'gap'
ch.height, ch.width = 14, 10.6
ws.add_chart(ch, 'E5')

# =============================================================== EN JUEGO 2027
ws = WS['EN JUEGO 2027']
header(ws, 'EN JUEGO 2027 · Qué se disputa en cada municipio',
       'Ordenado por Índice de disputa (0-100) = 50 % margen 2019 estrecho + 30 % municipio partido en la presidencial 2026 + 20 % cambio de fuerza 2019→2023. Es una estimación de Atlas, no un pronóstico.', 16)
EJ = M[M.elige_alcalde == 'Sí'].sort_values('indice_disputa', ascending=False)[[
    'indice_disputa', 'region', 'nombre_departamento', 'nombre_municipio', 'pob_tot_2026', 'alcalde_actual', 'fuerza_gobernante', 'respaldo_partidario',
    'concejo19_top3', 'margen_2019_pts', 'swing', 'bloque_2026', 'pres26_2v_izq', 'senado26_ganador', 'probabilidad_retencion_fuerza', 'actores_2027_identificados', 'lectura', 'codigo_divipola']].copy()
EJ['fuerza_gobernante'] = EJ.fuerza_gobernante.map(lambda x: labF(x) if isinstance(x, str) else x)
last, C = table(ws, EJ, 'tENJUEGO', widths={'respaldo_partidario': 40, 'concejo19_top3': 40, 'lectura': 70, 'alcalde_actual': 28, 'actores_2027_identificados': 28})
ws.conditional_formatting.add(f'{C["indice_disputa"]}6:{C["indice_disputa"]}{last}', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=100, color='ED7D31'))
ws.conditional_formatting.add(f'{C["pres26_2v_izq"]}6:{C["pres26_2v_izq"]}{last}', ColorScaleRule(start_type='num', start_value=0.2, start_color='1B4F72', mid_type='num', mid_value=0.5, mid_color='FFFFFF', end_type='num', end_value=0.8, end_color='8E44AD'))
for k, col in (('Territorio swing', 'F4B183'), ('Territorio disputado', RED), ('Territorio competitivo', AMBER), ('Territorio de alta incertidumbre', 'D9D2E9')):
    ws.conditional_formatting.add(f'{C["swing"]}6:{C["swing"]}{last}', CellIsRule(operator='equal', formula=[f'"{k}"'], fill=PatternFill('solid', fgColor=col)))
ws.freeze_panes = 'E6'

# =============================================================== MUNICIPIOS
ws = WS['MUNICIPIOS']
header(ws, 'MUNICIPIOS · Catálogo maestro', 'Una fila por entidad DIVIPOLA. Filtrá por región, departamento, fuerza o competitividad con las flechas de los encabezados.', 16)
MU = M[['codigo_divipola', 'nombre_municipio', 'nombre_departamento', 'region', 'tipo_entidad_territorial', 'pob_tot_2026', 'potencial_2026', 'pct_rural_2026', 'ipm_2018',
        'alcalde_actual', 'partido_gobernante', 'fuerza_gobernante', 'margen_2019_pts', 'swing', 'clasificacion_bastion', 'concejo19_primera_fuerza',
        'bloque_2026', 'pres26_2v_izq', 'senado26_ganador', 'participacion_senado26', 'indice_disputa', 'estado_informacion']].copy()
for c in ('fuerza_gobernante', 'concejo19_primera_fuerza'): MU[c] = MU[c].map(lambda x: labF(x) if isinstance(x, str) else x)
last, C = table(ws, MU, 'tMUNICIPIOS', widths={'partido_gobernante': 34, 'alcalde_actual': 28})
ws.conditional_formatting.add(f'{C["margen_2019_pts"]}6:{C["margen_2019_pts"]}{last}', CellIsRule(operator='lessThan', formula=['5'], fill=PatternFill('solid', fgColor=RED)))
ws.conditional_formatting.add(f'{C["indice_disputa"]}6:{C["indice_disputa"]}{last}', DataBarRule(start_type='num', start_value=0, end_type='num', end_value=100, color='ED7D31'))

# =============================================================== DEPARTAMENTOS
ws = WS['DEPARTAMENTOS']
header(ws, 'DEPARTAMENTOS · 32 departamentos + Bogotá D.C.', 'Gobernador 2023, asamblea 2019, presidencial 2026 y composición de las alcaldías.', 16)
pres = pd.read_csv(os.path.join(CLEAN, 'fact_presidenciales.csv'), dtype={'codigo_divipola': str})
p2 = pres[(pres.anio == 2026) & (pres.vuelta == 2) & (pres.tipo == 'Candidato')].assign(d=lambda x: x.codigo_divipola.str[:2])
pd2 = p2.groupby(['d', 'espectro']).votos.sum().unstack(fill_value=0); pd2 = pd2.div(pd2.sum(axis=1), axis=0)
a19 = ASA[ASA.anio == 2019].sort_values('curules_departamento', ascending=False)
top_a = a19.groupby('departamento_id').apply(lambda x: ' · '.join(f'{labF(r.fuerza)} {int(r.curules_departamento)}' for r in x.head(3).itertuples() if r.curules_departamento > 0), include_groups=False)
DD = dep[['departamento_id', 'nombre_departamento', 'region', 'capital', 'n_municipios', 'pob_tot_2026', 'gobernador_actual', 'partido_o_coalicion_gobernador',
          'margen_gob_2023_pts', 'alcaldias_2023_partido', 'alcaldias_2023_coalicion', 'alcaldias_2023_otras']].copy()
DD['asamblea19_top3'] = DD.departamento_id.map(top_a)
DD['pres26_2v_izq'] = DD.departamento_id.map(pd2.get('Izquierda'))
DD['partido_o_coalicion_gobernador'] = DD.partido_o_coalicion_gobernador.astype(str).str.split('(').str[0].str.strip().replace('nan', '')
last, C = table(ws, DD, 'tDEPARTAMENTOS', widths={'partido_o_coalicion_gobernador': 40, 'gobernador_actual': 30})
ws.conditional_formatting.add(f'{C["pres26_2v_izq"]}6:{C["pres26_2v_izq"]}{last}', ColorScaleRule(start_type='num', start_value=0.2, start_color='1B4F72', mid_type='num', mid_value=0.5, mid_color='FFFFFF', end_type='num', end_value=0.8, end_color='8E44AD'))

# =============================================================== FUERZAS
ws = WS['FUERZAS']
header(ws, 'FUERZAS · Peso territorial de cada partido', 'Alcaldías y gobernaciones con aval propio (las coaliciones aparecen aparte), concejos y asambleas 2019 y Senado 2026. El concejo es la mejor medida de la fuerza propia de cada partido.', 16)
c19 = CON[CON.anio == 2019]
S26 = {'Pacto Histórico': 'PACTO_HISTORICO', 'Centro Democrático': 'CENTRO_DEMOCRATICO', 'La U': 'LA_U', 'Liberal': 'LIBERAL', 'Conservador': 'CONSERVADOR',
       'Cambio Radical – Alma': 'CAMBIO_RADICAL', 'Alianza por Colombia': 'ALIANZA_VERDE', 'MAIS': 'MAIS', 'AICO': 'AICO', 'Fuerza Ciudadana': 'FUERZA_CIUDADANA',
       'Creemos': 'CREEMOS', 'Salvación Nacional': 'SALVACION_NACIONAL'}
sen_w = M.senado26_ganador.map(S26).value_counts()
FZ = pd.DataFrame(index=sorted(set(M.fuerza_gobernante.dropna()) | set(c19.fuerza) | set(GOB.fuerza.dropna())))
FZ['alcaldias_2023'] = M.fuerza_gobernante.value_counts()
FZ['pob_gobernada_2026'] = M.groupby('fuerza_gobernante').pob_tot_2026.sum()
FZ['gobernaciones_2023'] = GOB.fuerza.value_counts()
FZ['municipios_1a_fuerza_concejo19'] = M.concejo19_primera_fuerza.value_counts()
FZ['curules_concejo19'] = c19.groupby('fuerza').curules.sum()
FZ['votos_concejo19'] = c19.groupby('fuerza').votos.sum()
FZ['pct_votos_concejo19'] = FZ.votos_concejo19 / c19.drop_duplicates(['codigo_divipola']).validos.sum()
FZ['curules_asamblea19'] = a19.groupby('fuerza').curules_departamento.sum()
FZ['municipios_ganados_senado26'] = sen_w
FZ = FZ.fillna(0)
FZ = FZ[(FZ.alcaldias_2023 + FZ.curules_concejo19 + FZ.gobernaciones_2023) > 0].sort_values('curules_concejo19', ascending=False)
FZ.insert(0, 'fuerza', [labF(k) for k in FZ.index])
FZ['estado_legal_2026'] = ['Vigente' if k in VIGENTES_2026 else ('—' if k in ('COALICION', 'GSC', 'OTRA_LOCAL') else 'No figura en el listado 2026') for k in FZ.index]
FZ = FZ.reset_index(drop=True)
from labels import L as LBL
LBL.update({'alcaldias_2023': 'Alcaldías 2023', 'pob_gobernada_2026': 'Población gobernada 2026', 'gobernaciones_2023': 'Gobernaciones 2023',
            'municipios_1a_fuerza_concejo19': 'Municipios donde es 1.ª fuerza (concejo 2019)', 'curules_concejo19': 'Curules concejo 2019',
            'votos_concejo19': 'Votos concejo 2019', 'pct_votos_concejo19': '% votos concejo 2019', 'curules_asamblea19': 'Curules asamblea 2019',
            'municipios_ganados_senado26': 'Municipios ganados Senado 2026', 'estado_legal_2026': 'Personería jurídica 2026', 'fuerza': 'Fuerza'})
last, C = table(ws, FZ, 'tFUERZAS', hdr_h=44)
for col in ('alcaldias_2023', 'curules_concejo19', 'municipios_ganados_senado26'):
    ws.conditional_formatting.add(f'{C[col]}6:{C[col]}{last}', DataBarRule(start_type='min', end_type='max', color='5B9BD5'))
ws.freeze_panes = 'B6'
# alcaldías por fuerza × región
reg = M[M.fuerza_gobernante.notna()].pivot_table(index='fuerza_gobernante', columns='region', values='codigo_divipola', aggfunc='count', fill_value=0)
reg = reg.loc[reg.sum(axis=1).sort_values(ascending=False).index]; reg.insert(0, 'fuerza', [labF(k) for k in reg.index]); reg['Total'] = reg.drop(columns='fuerza').sum(axis=1)
r0 = last + 3; ws.cell(r0 - 1, 1, 'Alcaldías 2024-2027 por fuerza y región').font = Font(name=FONT, bold=True, size=12, color=NAVY)
last2, _ = table(ws, reg.reset_index(drop=True), 'tFUERZAS_REGION', row=r0, labels=True, style='TableStyleLight9', freeze=False)
ch = BarChart(); ch.type = 'bar'; ch.style = 10; ch.title = 'Curules de concejo 2019 por fuerza (10 primeras)'; ch.legend = None
ch.add_data(Reference(ws, min_col=ord(C['curules_concejo19']) - 64, min_row=5, max_row=min(15, last)), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=6, max_row=min(15, last))); ch.height, ch.width = 9, 16; ch.y_axis.majorGridlines = None
ws.add_chart(ch, f'{CL(len(FZ.columns) + 2)}5')

# =============================================================== ACTORES 2027
ws = WS['ACTORES 2027']
header(ws, 'ACTORES 2027 · Aspirantes y novedades', 'Nombres mencionados en prensa (no son candidaturas inscritas; inscripción 30-jun al 31-jul-2027). Se actualiza con el monitoreo semanal (pull request en GitHub).', 12)
AC = PROS.rename(columns={'cod_divipola': 'codigo_territorio'})[['nombre', 'territorio', 'codigo_territorio', 'dignidad', 'partido_mencionado', 'estado', 'cargo_o_trayectoria', 'descripcion_fuente', 'fuente_id']]
LBL.update({'nombre': 'Nombre', 'territorio': 'Territorio', 'codigo_territorio': 'Código', 'dignidad': 'Dignidad', 'partido_mencionado': 'Partido mencionado',
            'estado': 'Estado', 'cargo_o_trayectoria': 'Cargo o trayectoria', 'descripcion_fuente': 'Qué dice la fuente', 'fuente_id': 'Fuente'})
last, C = table(ws, AC, 'tACTORES', widths={'descripcion_fuente': 60, 'cargo_o_trayectoria': 36, 'dignidad': 30})
dv(ws, f'{C["estado"]}6:{C["estado"]}{last + 200}', 'estado_candidatura')
for est, col in (('Aspirante', AMBER), ('Precandidato', AMBER), ('Candidato inscrito', GREEN), ('Candidato en firme', GREEN), ('Candidato retirado', RED)):
    ws.conditional_formatting.add(f'{C["estado"]}6:{C["estado"]}{last + 200}', CellIsRule(operator='equal', formula=[f'"{est}"'], fill=PatternFill('solid', fgColor=col)))
r0 = last + 3; ws.cell(r0 - 1, 1, 'Noticias y novedades').font = Font(name=FONT, bold=True, size=12, color=NAVY)
NW = NEWS[['fecha', 'titulo', 'resumen', 'persona_relacionada', 'categoria', 'estado_verificacion', 'url']].copy()
LBL.update({'fecha': 'Fecha', 'titulo': 'Título', 'resumen': 'Resumen', 'persona_relacionada': 'Persona', 'categoria': 'Categoría', 'estado_verificacion': 'Verificación', 'url': 'Enlace'})
last2, C2 = table(ws, NW, 'tNOTICIAS', row=r0, widths={'titulo': 60, 'resumen': 60, 'url': 30}, freeze=False)
for r in range(r0 + 1, last2 + 1):
    u = ws[f'{C2["url"]}{r}'].value
    if u: ws[f'{C2["url"]}{r}'].hyperlink = u; ws[f'{C2["url"]}{r}'].font = Font(name=FONT, color='0563C1', underline='single', size=9)

# =============================================================== SIMULADOR
ws = WS['SIMULADOR']
header(ws, 'SIMULADOR · ¿Qué alcaldías cambiarían?', 'Base: alcaldía 2019 (último resultado oficial completo). Elegí una fuerza y cuántos puntos pierde frente a su rival: si su margen queda negativo, cambia. Escenario hipotético.', 12)
ws['A5'] = 'Fuerza afectada'; ws['B5'] = 'TODAS'; ws['A6'] = 'Puntos que pierde (swing)'; ws['B6'] = 3
for k in ('B5', 'B6'): ws[k].fill = PatternFill('solid', fgColor='FFF2CC'); ws[k].font = Font(name=FONT, bold=True, size=12)
dv(ws, 'B5', 'fuerza'); ws.column_dimensions['A'].width = 34; ws.column_dimensions['B'].width = 24
SIM = IND[IND.anio == 2019][['codigo_divipola', 'nombre_municipio', 'departamento_id', 'organizacion_ganadora', 'fuerza_ganadora', 'margen_pts']].dropna(subset=['margen_pts']).copy()
SIM['margen_simulado'] = None; SIM['cambia'] = None
LBL.update({'organizacion_ganadora': 'Organización ganadora 2019', 'fuerza_ganadora': 'Fuerza 2019', 'margen_pts': 'Margen 2019 (pts)', 'margen_simulado': 'Margen simulado (pts)', 'cambia': 'Resultado'})
ws.freeze_panes = 'A12'
last, C = table(ws, SIM, 'tSIMULADOR', row=11, widths={'organizacion_ganadora': 36})
for r in range(12, last + 1):
    ws[f'{C["margen_simulado"]}{r}'] = f'=IF(OR($B$5="TODAS",{C["fuerza_ganadora"]}{r}=$B$5),{C["margen_pts"]}{r}-2*$B$6,{C["margen_pts"]}{r})'
    ws[f'{C["margen_simulado"]}{r}'].number_format = '0.0'; ws[f'{C["cambia"]}{r}'] = f'=IF({C["margen_simulado"]}{r}<0,"CAMBIA","Retiene")'
ws.conditional_formatting.add(f'{C["cambia"]}12:{C["cambia"]}{last}', CellIsRule(operator='equal', formula=['"CAMBIA"'], fill=PatternFill('solid', fgColor=RED)))
card(ws, 5, 4, 'Alcaldías que cambiarían', f'=COUNTIF({C["cambia"]}12:{C["cambia"]}{last},"CAMBIA")', color='C00000')
card(ws, 5, 6, '% del total', f'=COUNTIF({C["cambia"]}12:{C["cambia"]}{last},"CAMBIA")/COUNTA({C["cambia"]}12:{C["cambia"]}{last})', '0.0%')

# =============================================================== DASHBOARD
ws = WS['DASHBOARD']
header(ws, 'DASHBOARD · Atlas Colombia 2027', f'Elecciones territoriales del 31-oct-2027 · corte {FECHA_CORTE}.', 16)
for c in range(1, 17): ws.column_dimensions[CL(c)].width = 11
card(ws, 5, 1, 'Días a la elección', '=DATE(2027,10,31)-TODAY()', color='C00000')
card(ws, 5, 3, 'Municipios que eligen alcalde', f'=COUNTIF(dMUN[elige_alcalde],"Sí")')
card(ws, 5, 5, 'Alcaldes 2023 identificados', '=COUNTA(dMUN[alcalde_actual])')
card(ws, 5, 7, 'Territorios swing / disputados', '=COUNTIF(dMUN[swing],"Territorio swing")+COUNTIF(dMUN[swing],"Territorio disputado")', color=ORANGE)
card(ws, 5, 9, 'Municipios donde ganó Cepeda 2026', '=COUNTIF(dMUN[pres26_2v_izq],">="&0.5)', color='8E44AD')
card(ws, 5, 11, 'Actores 2027 registrados', '=COUNTA(tACTORES[Nombre])')
card(ws, 5, 13, 'Potencial electoral 2026', '=SUM(dMUN[potencial_2026])', color=TEAL, w=3)
def mini(r0, c0, title, items, name, chart_title, anchor, ctype='bar', h=8.5, w=13):
    ws.cell(r0, c0, title).font = Font(name=FONT, bold=True, color=NAVY, size=11)
    ws.cell(r0 + 1, c0, 'Categoría'); ws.cell(r0 + 1, c0 + 1, 'Municipios')
    for i, (lb, f_) in enumerate(items, start=r0 + 2): ws.cell(i, c0, lb); ws.cell(i, c0 + 1, f_)
    t = Table(displayName=name, ref=f'{CL(c0)}{r0 + 1}:{CL(c0 + 1)}{r0 + 1 + len(items)}'); t.tableStyleInfo = TableStyleInfo(name='TableStyleLight9', showRowStripes=True); ws.add_table(t)
    ch = BarChart(); ch.type = ctype; ch.style = 10; ch.title = chart_title; ch.legend = None; ch.y_axis.majorGridlines = None
    ch.add_data(Reference(ws, min_col=c0 + 1, min_row=r0 + 1, max_row=r0 + 1 + len(items)), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=c0, min_row=r0 + 2, max_row=r0 + 1 + len(items))); ch.height, ch.width = h, w
    ws.add_chart(ch, anchor)
    return r0 + 3 + len(items)
fz_top = M.fuerza_gobernante.value_counts().head(12).index
r1 = mini(9, 1, 'Alcaldías por fuerza (2023)', [(labF(k), f'=COUNTIF(dMUN[fuerza_gobernante],"{k}")') for k in fz_top], 'dashFuerza', 'Alcaldías 2024-2027 por fuerza', 'D9')
c_top = M.concejo19_primera_fuerza.value_counts().head(10).index
r2 = mini(r1 + 1, 1, '1.ª fuerza en el concejo 2019', [(labF(k), f'=COUNTIF(dMUN[concejo19_primera_fuerza],"{k}")') for k in c_top], 'dashConcejo', 'Primera fuerza en el concejo 2019', f'D{r1 + 1}')
sw = ['Territorio swing', 'Territorio disputado', 'Territorio competitivo', 'Territorio de alta incertidumbre', 'Territorio fragmentado', 'Estable']
r3 = mini(9, 10, 'Competitividad', [(k.replace('Territorio ', '').capitalize(), f'=COUNTIF(dMUN[swing],"{k}")') for k in sw], 'dashSwing', 'Competitividad / swing', 'M9', h=7, w=11)
r4 = mini(r3 + 1, 10, 'Ganó Senado 2026', [(k, f'=COUNTIF(dMUN[senado26_ganador],"{k}")') for k in M.senado26_ganador.value_counts().head(7).index], 'dashSenado', 'Municipios ganados al Senado 2026', f'M{r3 + 1}', h=7, w=11)
png = os.path.join(CLEAN, 'mapa_fuerza_2023.png')
if os.path.exists(png):
    img = XLImage(png); img.width, img.height = img.width * .62, img.height * .62; ws.add_image(img, f'J{r4 + 1}')

# =============================================================== HOJAS MAPA (títulos y leyendas; 03_maps_xml.py dibuja las formas)
SPEC = maps_spec(enrich(mun, BAS), GOB)
LC = 23
for name, sp in SPEC.items():
    ws = WS[name]; header(ws, sp['title'], sp['sub'], 30)
    ws.cell(5, LC, sp['ltitle']).font = Font(name=FONT, bold=True, size=11, color=NAVY)
    for i, (lb, colr) in enumerate(sp['legend'], start=6):
        c = ws.cell(i, LC); c.fill = PatternFill('solid', fgColor=colr.lstrip('#')); c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        ws.cell(i, LC + 1, lb).font = Font(name=FONT, size=9)
    ws.column_dimensions[CL(LC)].width = 3; ws.column_dimensions[CL(LC + 1)].width = 34
    nr = 6 + len(sp['legend']) + 1
    t_ = ('Pasá el mouse sobre un departamento para ver gobernador y organización; clic: abre el mapa interactivo en línea.' if name == 'MAPA GOBERNACIONES' else
          'Pasá el mouse sobre un municipio para ver sus datos; clic: abre el MAPA INTERACTIVO en línea con sus sectores censales y puestos. Recuadro: zona andina ampliada; arriba a la izquierda, San Andrés y Providencia.')
    c = ws.cell(nr, LC, t_); c.font = Font(name=FONT, size=8, italic=True, color='595959'); c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.merge_cells(start_row=nr, start_column=LC, end_row=nr + 4, end_column=LC + 1)

# =============================================================== LEEME
ws = WS['LEEME']; header(ws, 'LEEME · Cómo leer este archivo', 'Definiciones, fuentes y limitaciones. Las tablas completas están en BASE_DATOS_ATLAS_COLOMBIA_2027.xlsx.', 6)
ws.column_dimensions['A'].width = 30; ws.column_dimensions['B'].width = 110
items = [
    ('Fuerza', 'Partido nacional que avaló al ganador. Si ganó una coalición, figura como «Coalición» (sus votos no se reparten entre partidos); «Organización local» = movimiento o GSC sin partido nacional identificable.'),
    ('Respaldo partidario', 'Partidos de la coalición ganadora según Wikipedia; si no hay dato, la primera fuerza del concejo 2019 como referencia de quién pesa en el municipio.'),
    ('Concejo 2019', 'Votos y curules por organización (CEDAE). Es la mejor medida de la fuerza propia de cada partido en cada municipio.'),
    ('Competitividad / swing', 'Con umbrales de 5/10 pts: swing = cambió la fuerza 2019→2023 con margen 2019 < 10; disputado = 2015 y 2019 < 10; competitivo = 2019 < 5; alta incertidumbre = ganó coalición/local con margen 2019 < 10; fragmentado = NEP 2019 ≥ 3,5.'),
    ('Índice de disputa 2027', '0-100 = 50 % margen 2019 estrecho (0 pts → 1, ≥30 pts → 0) + 30 % cuán partido estuvo el municipio en la presidencial 2026 (50/50 → 1) + 20 % cambio de fuerza 2019→2023. Estimación de Atlas para priorizar, no un pronóstico.'),
    ('P(la fuerza retiene)', 'Modelo base v0.1: tasa histórica 2003-2023 con que una fuerza retiene la alcaldía según haya repetido o no. Backtest 2019→2023 algo mejor que una constante.'),
    ('Presidencial 2026', 'Votos por candidato y municipio (Esri Colombia con datos de la Registraduría). % Cepeda = Izquierda en 2.ª vuelta; De la Espriella = Derecha.'),
    ('Puestos 2026', 'Escrutinio legislativas 8-mar-2026 por puesto; perfil del entorno = sector censal DANE 2018 donde está el puesto.'),
    ('Limitaciones', 'Alcaldía 2023: sólo el ganador es confiable (falta escrutinio oficial, bloqueado fuera de Colombia). Sin encuestas verificadas. Actores 2027 = prensa, no inscripciones.'),
    ('Mapa interactivo', MAP_URL.rsplit('/entregables', 1)[0] + '/'),
    ('Fuentes', '; '.join(f'{r.fuente_id}: {r.institucion}' for r in FUE.itertuples())),
]
for i, (k, v) in enumerate(items, start=5):
    ws.cell(i, 1, k).font = Font(name=FONT, bold=True, size=10, color=NAVY)
    c = ws.cell(i, 2, v); c.font = Font(name=FONT, size=10); c.alignment = Alignment(wrap_text=True, vertical='top'); ws.row_dimensions[i].height = 44 if len(v) > 120 else 28

# =============================================================== INICIO
ws = WS['INICIO']; header(ws, 'ATLAS COLOMBIA 2027', 'Municipios. Territorio. Poder. Inteligencia. · Elecciones territoriales 31-oct-2027 (período 2028-2031)', 10)
ws.column_dimensions['A'].width = 3
for c in 'BCDEFG': ws.column_dimensions[c].width = 22
cards = [('DASHBOARD', 'El país en un vistazo: fuerzas, concejos, competitividad y Senado 2026.'), ('FICHA', 'Todo sobre un municipio: poder local, historia, concejo y voto 2026.'),
         ('EN JUEGO 2027', 'Ranking de municipios por índice de disputa, con la lectura política de cada uno.'), ('FUERZAS', 'Peso de cada partido: alcaldías, concejos, asambleas y Senado.'),
         ('MUNICIPIOS', 'Catálogo con filtros por región, departamento y fuerza.'), ('DEPARTAMENTOS', 'Gobernadores, asambleas y presidencial 2026.'),
         ('ACTORES 2027', 'Aspirantes y novedades de prensa (monitoreo semanal).'), ('SIMULADOR', 'Mové puntos de votos y mirá qué alcaldías cambian.'),
         ('MAPA POLÍTICO', '5 mapas clickeables que abren el mapa web con sectores y puestos.'), ('LEEME', 'Definiciones, fuentes y limitaciones.')]
for i, (n, d) in enumerate(cards):
    r, c = 6 + (i // 2) * 4, 2 + (i % 2) * 3
    ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + 1); ws.merge_cells(start_row=r + 1, start_column=c, end_row=r + 2, end_column=c + 1)
    a = ws.cell(r, c, n); a.hyperlink = f"#'{n}'!A1"; a.font = Font(name=FONT, size=13, bold=True, color=WHITE); a.fill = PatternFill('solid', fgColor=NAVY if i % 3 else TEAL)
    a.alignment = Alignment(vertical='center', indent=1)
    b = ws.cell(r + 1, c, d); b.font = Font(name=FONT, size=9, color='404040'); b.alignment = Alignment(wrap_text=True, vertical='top', indent=1)
    for rr in (r + 1, r + 2):
        for cc in (c, c + 1): ws.cell(rr, cc).fill = PatternFill('solid', fgColor=GREY)
ws.row_dimensions[5].height = 8
note(ws, 'B27', f'Mapa interactivo en línea: {MAP_URL.rsplit("/entregables", 1)[0]}/ · Tablas completas: BASE_DATOS_ATLAS_COLOMBIA_2027.xlsx · Repo: github.com/licgermancardenas-crypto/COLOMBIA-MUNICIPIOS-2027', 'G28')

# barra de navegación legible: columnas A..K con ancho mínimo en todas las hojas visibles
for n in VIS:
    for c in range(1, len(NAV) + 1):
        cd = WS[n].column_dimensions[CL(c)]
        if (cd.width or 8.43) < 11: cd.width = 11
WS['DASHBOARD'].column_dimensions['A'].width = 22
wb.active = 0
path = os.path.join(OUT, 'BASE_MAESTRA_ATLAS_COLOMBIA_2027.xlsx')
wb.save(path); print('OK', path, round(os.path.getsize(path) / 1e6, 1), 'MB')
