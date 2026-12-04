"""Arma index.html a partir de los archivos de src/. Uso: python3 build.py"""
import json, pathlib
S = pathlib.Path(__file__).parent / 'src'
t = (S / 'template.html').read_text(encoding='utf-8')
seed = json.dumps(json.loads((S / 'datos-iniciales.json').read_text(encoding='utf-8')), ensure_ascii=False).replace('<', '\\u003c')
cfg = json.dumps(json.loads((S / 'config.json').read_text(encoding='utf-8')), ensure_ascii=False).replace('<', '\\u003c')
core = (S / 'core.js').read_text(encoding='utf-8').replace("if (typeof module !== 'undefined') module.exports = CORE;", '')
out = t.replace('/*LOGO*/', (S / 'logo.txt').read_text(encoding='utf-8').strip()).replace('/*SEED*/', seed).replace('/*CONFIG*/', cfg).replace('/*CORE*/', core).replace('/*APP*/', (S / 'app.js').read_text(encoding='utf-8'))
(pathlib.Path(__file__).parent / 'index.html').write_text(out, encoding='utf-8')
print('index.html listo:', len(out), 'caracteres')
