#!/usr/bin/env python3
"""Mete la base de datos (parques.py + lugares.py) dentro de index.html, entre /*DB>*/ y /*<DB*/.
Uso: python3 datos/build.py"""
import json, os, re, sys, unicodedata
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from parques import PARQUES
from lugares import LUGARES, MARCAS
from descripciones import DESC

HTML = os.path.join(HERE, '..', 'index.html')
src = open(HTML, encoding='utf-8').read()

def slug(s):
    s = unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode().lower()
    return re.sub(r'[^a-z0-9]+', '-', s).strip('-')[:40]

raw_ids = set(re.findall(r"^\['([a-z0-9]+)','(?:orl|mia|nyc)'", src, re.M))
errs = []
for l in LUGARES:
    if l[0] in raw_ids: errs.append('id repetido con la app: ' + l[0])
    if l[3] not in 'parques outlets foodie dulce cafe bar noche monumentos museos fotos naturaleza'.split(): errs.append('categoría rara: %s' % (l,))
for k in MARCAS:
    if k not in raw_ids and k not in {l[0] for l in LUGARES}: errs.append('marcas de un lugar que no existe: ' + k)

pk = {}
for k, p in PARQUES.items():
    mp = os.path.join(HERE, '..', 'mapas', k + '.json')
    pos = json.load(open(mp)).get('pos', {}) if os.path.exists(mp) else {}
    seen, items = set(), []
    for (n, tipo, zona, nota, flags) in p['items']:
        if zona not in p['zonas']: errs.append('%s: zona %s' % (k, zona))
        s = slug(n)
        while s in seen: s += '-2'
        seen.add(s)
        if len(nota) < 25 and n in DESC: nota = DESC[n]
        if len(nota) < 25: errs.append('sin descripción: %s / %s' % (k, n))
        items.append([s, n, tipo, zona, nota, flags] + (pos[n] if n in pos else []))
    pk[k] = {'n': p['nombre'], 'ab': p['abre'], 'z': {z: list(v) for z, v in p['zonas'].items()}, 'it': items}
if errs:
    print('\n'.join(errs)); sys.exit(1)

js = ('/*DB>*/\n// Generado por datos/build.py: no editar a mano.\n'
      'const PK=' + json.dumps(pk, ensure_ascii=False, separators=(',', ':')) + ';\n'
      'const RAW2=' + json.dumps([list(l) for l in LUGARES], ensure_ascii=False, separators=(',', ':')) + ';\n'
      'const MARCAS=' + json.dumps(MARCAS, ensure_ascii=False, separators=(',', ':')) + ';\n/*<DB*/')
if '/*DB>*/' in src:
    src = re.sub(r'/\*DB>\*/.*?/\*<DB\*/', lambda m: js, src, flags=re.S)
else:
    src = src.replace('const SHORT=', js + '\nconst SHORT=', 1)
open(HTML, 'w', encoding='utf-8').write(src)
n = sum(len(v['it']) for v in pk.values())
print('OK: %d ítems de parques en %d parques, %d lugares nuevos' % (n, len(pk), len(LUGARES)))
