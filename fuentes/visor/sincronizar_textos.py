"""Copia los textos del visor (textos/*.json) al bloque T_VISOR de Codigo.gs.

Así, quien traduce la interfaz desde la hoja (🌐 Idioma de los menús) también ve y traduce los textos del visor.
Uso, desde la raíz del repositorio: python3 fuentes/visor/sincronizar_textos.py
"""
import json, glob, os, re

AQUI = os.path.dirname(os.path.abspath(__file__))
GS = os.path.abspath(os.path.join(AQUI, '..', '..', 'Codigo.gs'))

V = {}
for f in sorted(glob.glob(os.path.join(AQUI, 'textos', '*.json'))):
    with open(f, encoding='utf-8') as archivo:
        V.update(json.load(archivo))

with open(GS, encoding='utf-8') as archivo:
    s = archivo.read()

inicio = s.index('const T_VISOR = {\n')
fin_relativo = s.index('\n};', inicio)
fin = fin_relativo + len('\n};')
bloque = ('const T_VISOR = {\n' +
          ',\n'.join('  %s: %s' % (json.dumps(k, ensure_ascii=False), json.dumps(v, ensure_ascii=False))
                      for k, v in sorted(V.items())) +
          '\n};')

s = s[:inicio] + bloque + s[fin:]
# Elimina ampliaciones puntuales antiguas para que el JSON de fuentes sea la única autoridad.
s = re.sub(r'\nObject\.assign\(T_VISOR, \{[\s\S]*?\}\);(?=\nObject\.assign\(T_(?:VISOR|ES),)', '', s)

with open(GS, 'w', encoding='utf-8') as archivo:
    archivo.write(s)

print('T_VISOR actualizado en Codigo.gs:', len(V), 'textos')
