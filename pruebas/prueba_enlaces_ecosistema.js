const fs = require('fs');
const path = require('path');
const root = path.resolve(__dirname, '..');
const body = fs.readFileSync(path.join(root, 'fuentes/visor/02_body.html'), 'utf8');
const css = fs.readFileSync(path.join(root, 'fuentes/visor/01_head.html'), 'utf8');
const texts = JSON.parse(fs.readFileSync(path.join(root, 'fuentes/visor/textos/visor_es.json'), 'utf8'));
const sw = fs.readFileSync(path.join(root, 'sw.js'), 'utf8');
const gs = fs.readFileSync(path.join(root, 'Codigo.gs'), 'utf8');
const required = [
  ['AppSheet', 'https://www.appsheet.com/template/AppDef?appName=Taniuk-930785612&amp;appId=dda35e83-54b5-448e-a54c-872e6f5d98b3&amp;quickStart=False#Manage.Author.TeamWork'],
  ['Taniuk Lab', 'https://joalesmu.github.io/Taniuk_Lab/'],
  ['Vírgula', 'https://joalesmu.github.io/virgula/']
];
for (const [label, href] of required) {
  if (!body.includes(href)) throw new Error(`Falta el enlace de ${label}`);
  if (!body.includes('target="_blank" rel="noopener noreferrer"')) throw new Error(`Falta protección de navegación en ${label}`);
}
for (const key of ['visor.ecosistema.aria','visor.ecosistema.titulo','visor.ecosistema.appsheet','visor.ecosistema.lab','visor.ecosistema.virgula']) {
  if (!texts[key]) throw new Error(`Falta el texto traducible ${key}`);
}
if (!css.includes('.herramientas-ecosistema a:focus-visible')) throw new Error('Falta estilo de foco accesible');
if (!css.includes('@media(max-width:520px)')) throw new Error('Falta ajuste para pantallas pequeñas');
if (!sw.includes("const VERSION = 'taniuk-1.3.4';")) throw new Error('No se actualizó la caché del visor');
if (!gs.includes('Object.keys(T_VISOR).some(k => !tabla.filas[k])')) throw new Error('No se sincronizan las nuevas etiquetas del visor en TEXTOS');
console.log('OK: enlaces de AppSheet, Taniuk Lab y Vírgula; textos traducibles, accesibilidad y caché.');
