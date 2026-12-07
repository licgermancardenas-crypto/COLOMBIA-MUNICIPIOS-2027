"""Etiquetas legibles para columnas (hojas del Excel ejecutivo) y formato numérico por columna."""
L = {
    'codigo_divipola': 'Código DIVIPOLA', 'nombre_municipio': 'Municipio', 'nombre_departamento': 'Departamento', 'departamento_id': 'Cód. depto',
    'region': 'Región', 'tipo_entidad_territorial': 'Tipo de entidad', 'es_distrito_especial': 'Distrito especial', 'elige_alcalde': 'Elige alcalde',
    'mdm_grupo_2020': 'Grupo MDM 2020', 'area_km2_aprox': 'Superficie km² (aprox.)', 'pob_tot_2026': 'Población 2026', 'pob_tot_2027': 'Población 2027',
    'densidad_2026': 'Densidad 2026 (hab/km²)', 'pct_rural_2026': '% rural 2026', 'pob_cab_2026': 'Población cabecera 2026', 'pob_rur_2026': 'Población rural 2026',
    'censo_electoral_2019': 'Censo electoral 2019', 'participacion_alc_2019': 'Participación alcaldía 2019', 'potencial_2026': 'Potencial electoral 2026',
    'alcalde_actual': 'Alcalde 2024-2027', 'partido_gobernante': 'Organización del alcalde', 'tipo_org_gobernante': 'Tipo de organización',
    'fuerza_gobernante': 'Fuerza que gobierna', 'votos_ganador_2023': 'Votos alcalde 2023', 'pct_ganador_2023': '% alcalde 2023',
    'fuerza_2019': 'Fuerza ganadora 2019', 'margen_2019_pts': 'Margen alcaldía 2019 (pts)', 'integrantes_coalicion': 'Partidos de la coalición',
    'nbi_2018': 'NBI 2018 (%)', 'ipm_2018': 'IPM 2018 (%)', 'estado_informacion': 'Estado de la información',
    'concejo19_primera_fuerza': '1.ª fuerza concejo 2019', 'concejo19_pct_primera': '% 1.ª fuerza concejo 2019', 'concejo19_top3': 'Concejo 2019: 3 primeras (votos · curules)',
    'concejo19_curules_por_fuerza': 'Concejo 2019: curules por fuerza', 'concejo19_nep': 'Fragmentación concejo 2019 (NEP)',
    'pres26_2v_ganador': 'Ganó presidencial 2026 (2.ª v.)', 'pres26_2v_pct_ganador': '% ganador presid. 2026 (2.ª v.)', 'pres26_2v_izq': '% Cepeda 2026 (2.ª v.)',
    'pres26_2v_margen_pts': 'Margen presid. 2026 (pts)', 'swing_izq_22_26_2v_pts': 'Cambio izquierda 2022→2026 (pts)', 'bloque_2026': 'Bloque presidencial 2026',
    'pres22_2v_izq': '% Petro 2022 (2.ª v.)', 'senado26_ganador': 'Ganó Senado 2026', 'senado26_pct_ganador': '% ganador Senado 2026',
    'camara26_ganador': 'Ganó Cámara 2026', 'cd_senado26_pct': '% Centro Democrático Senado 2026', 'participacion_senado26': 'Participación Senado 2026',
    'puestos_2026': 'Puestos de votación', 'puestos_ganados_senado26': 'Puestos ganados Senado 2026',
    'swing': 'Competitividad / swing', 'clasificacion_bastion': 'Bastión', 'fuerza_dominante': 'Fuerza dominante 2007-2023',
    'probabilidad_retencion_fuerza': 'P(la fuerza retiene) · modelo', 'actores_2027_identificados': 'Actores 2027 en prensa',
    'indice_disputa': 'Índice de disputa 2027 (0-100)', 'lectura': 'Lectura política', 'respaldo_partidario': 'Respaldo partidario documentado',
    'gobernador_actual': 'Gobernador 2024-2027', 'partido_o_coalicion_gobernador': 'Organización del gobernador', 'margen_gob_2023_pts': 'Margen gobernación 2023 (pts)',
    'n_municipios': 'Municipios', 'capital': 'Capital', 'asamblea19_top3': 'Asamblea 2019: 3 primeras (curules)', 'nep_medio_alc_2019': 'NEP medio alcaldías 2019',
    'alcaldias_2023_partido': 'Alcaldías de partido', 'alcaldias_2023_coalicion': 'Alcaldías de coalición', 'alcaldias_2023_otras': 'Alcaldías locales/GSC',
}
def lab(c): return L.get(c, c.replace('_', ' ').capitalize())

def fmt(c):
    c = c.lower()
    if c.startswith(('pct', '%')) or c.endswith(('_pct', '_izq', '_cen', '_der', '_cizq', '_cder')) or 'participacion' in c or 'porcentaje' in c \
            or c.startswith(('probabilidad', 'concentracion', 'fragmentacion')) or c in ('pct_rural_2026', 'prob_retencion', 'tasa_global') \
            or ('pct' in c and 'pts' not in c) or c.startswith('sector_pct'):
        return '0.0%'
    if 'pts' in c or c.startswith(('margen', 'nep', 'volatilidad', 'var_', 'densidad', 'area', 'nbi', 'ipm', 'miseria', 'mdm_puntaje', 'concejo19_nep', 'indice')):
        return '#,##0.0'
    if c.startswith(('votos', 'pob_', 'censo', 'sufragantes', 'validos', 'n_', 'curules', 'potencial', 'puestos_2026', 'mujeres', 'hombres', 'sector_poblacion',
                     'retenciones', 'casos', 'victorias', 'candidaturas', 'alcaldias', 'gobernaciones', 'municipios')):
        return '#,##0'
    return None
