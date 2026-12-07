"""Descarga voto nacional reciente por municipio (Esri Colombia con datos de la Registraduría) a raw/votos2026/:
- Senado y Cámara 2026: ganador, participación y potencial por municipio.
- Presidenciales 2018, 2022 y 2026 (1.ª y 2.ª vuelta): votos por candidato y espectro, por municipio.
- Geometría de un registro por municipio de la presidencial (para asignar código DIVIPOLA por ubicación).
- Voto del Centro Democrático al Senado 2026 por municipio."""
import json, os, time, urllib.request, urllib.parse
R = 'https://ags.esri.co/arcgis/rest/services'
OUTD = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'raw', 'votos2026'); os.makedirs(OUTD, exist_ok=True)
def get(url, params):
    for k in range(5):
        try: return json.load(urllib.request.urlopen(url + '?' + urllib.parse.urlencode(params), timeout=300))
        except Exception as e: print('reintento', k, e, flush=True); time.sleep(5)
    raise SystemExit('fallo ' + url)
def pages(url, where='1=1', fields='*', geom=False, extra=None, page=1000):
    out, off = [], 0
    while True:
        p = dict(where=where, outFields=fields, returnGeometry=str(geom).lower(), f='json', resultOffset=off, resultRecordCount=page, orderByFields='OBJECTID')
        if extra: p.update(extra)
        d = get(url + '/query', p)
        if 'error' in d: raise SystemExit(str(d['error']))
        fs = d.get('features', [])
        if not fs: break
        out += fs; off += len(fs)
    return out
def save(name, obj): json.dump(obj, open(os.path.join(OUTD, name), 'w', encoding='utf-8'), ensure_ascii=False); print(name, len(obj))
for corp in ('Senado', 'Camara'):
    save(f'{corp.lower()}_municipio_2026.json', [f['attributes'] for f in pages(f'{R}/Elecciones_8_Marzo_2026/Escrutinios_{corp}_2026/MapServer/1',
         fields='codigoMunicipioCompleto,nombreMunicipio,Candidato_Ganador,Partido_Ganador,Votos_Ganador,votos_validos,votos_nulos,votos_no_marcados,Potencial_Electoral,Participacion,PORC_participacion_local')])
P = f'{R}/Elecciones2025/Elecciones_Presidenciales/MapServer/1'
save('presidenciales_municipio.json', [f['attributes'] for f in pages(P, fields='OBJECTID,nombreDepartamento,nombreMunicipio,Candidato,Partido,Espectro,Votos,año,vueltaPresidencial')])
g = pages(P, where="vueltaPresidencial='Segunda Vuelta 2026' AND Votos=Votos_Ganador", fields='nombreDepartamento,nombreMunicipio', geom=True,
          extra=dict(outSR=4326, maxAllowableOffset=0.01, geometryPrecision=4), page=500)
save('presidenciales_geom_2026.json', [dict(a=f['attributes'], g=f['geometry']) for f in g])
save('cd_senado_2026.json', [f['attributes'] for f in pages(f'{R}/Elecciones_8_Marzo_2026/Senadores/MapServer/0', fields='mpio_cdpmp,voto_cd_senado_2026,voto_valido_senado_2026,pct_cd_senado_2026')])
