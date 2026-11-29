// Prueba aislada del flujo de traducción local del visor.
const fs = require('fs');
const vm = require('vm');
const path = require('path');
const root = path.join(__dirname, '..');
const source = fs.readFileSync(path.join(root, 'fuentes/visor/03_core.js'), 'utf8');

const V_ES = {
  'visor.test.bienvenida': 'Welcome',
  'visor.test.contador': 'There are {n} words',
  'visor.test.ayuda': 'Press {key} to continue'
};
const memoria = {};
const LS = {
  get: (k, d) => Object.prototype.hasOwnProperty.call(memoria, k) ? memoria[k] : d,
  set: (k, v) => { memoria[k] = v; return true; },
  del: k => { delete memoria[k]; }
};
const I18nStub = {
  instaladas: {},
  delCatalogo: {},
  textosDe: c => (I18nStub.instaladas[c] || I18nStub.delCatalogo[c] || {}).textos || {}
};
const _i = (k, v) => {
  let s = k;
  for (const [name, value] of Object.entries(v || {})) s = s.replaceAll(`{${name}}`, String(value));
  return s;
};
const globals = {
  V_ES, LS, I18n: I18nStub, _i, _ih: _i,
  FORMATO_INTERFAZ: 'catalogo-lenguas-interfaz',
  document: { documentElement: { lang: 'es' }, querySelectorAll: () => [] },
  $: () => null,
  Date, Intl, FileReader: function () {}, URL, Blob, confirm: () => true,
  descargar: () => {}, UI: { toast: () => {}, cerrarModal: () => {}, refrescar: () => {} },
  Datos: { cabecera: () => {} },
  esc: s => String(s ?? '').replace(/[&<>"']/g, ''),
  CSS: { escape: s => s }
};

function extract(startToken, endToken, name) {
  const a = source.indexOf(startToken);
  const b = source.indexOf(endToken, a);
  if (a < 0 || b < 0) throw new Error(`No se pudo extraer ${name}`);
  return source.slice(a, b).replace(startToken, `globalThis.${name} = {`);
}

const i18nStart = 'const I18n = {';
const i18nEnd = ';\nconst _rellenarI';
const i18nA = source.indexOf(i18nStart);
const i18nB = source.indexOf(i18nEnd, i18nA);
if (i18nA < 0 || i18nB < 0) throw new Error('No se encontró I18n');
const i18nSource = source.slice(i18nA, i18nB + 1).replace(i18nStart, 'globalThis.I18n = {');

const interfaceSource = extract('const Interfaz = {', '\n\n/* =============================================\n   ACCESIBILIDAD', 'Interfaz');
vm.createContext(globals);
vm.runInContext(i18nSource, globals);
vm.runInContext(interfaceSource, globals);

const I18n = globals.I18n;
const Interfaz = globals.Interfaz;
const ok = (condition, message) => {
  if (!condition) throw new Error(message);
};

const proposal = Interfaz.plantilla();
proposal.meta.codigo = 'nah';
proposal.meta.nombre = 'Nāhuatl';
proposal.meta.nombreEs = 'Náhuatl';
proposal.meta.traductores = 'Equipo comunitario';
proposal.meta.avala = 'Consejo de hablantes';
proposal.textos['visor.test.bienvenida'] = '¡Kuali!';
proposal.textos['visor.test.contador'] = 'Mochi {n} tlahtolli';
proposal.textos['visor.test.ayuda'] = 'Toca {key} para continuar';
Interfaz.propuesta = proposal;

const progress = Interfaz.progreso();
ok(progress.traducidos === 3 && progress.total === 3 && progress.porcentaje === 100, 'el porcentaje debe contar todas las claves');

const packageData = Interfaz.paquete();
ok(packageData.formato === 'catalogo-lenguas-interfaz', 'debe conservar el formato existente de Taniuk');
ok(packageData.alcance === 'visor', 'debe indicar que la propuesta cubre las cadenas del visor, no los menús administrativos');
ok(packageData.codigo === 'nah' && packageData.nombre === 'Nāhuatl', 'debe conservar los metadatos de lengua');
ok(packageData.textos['visor.test.bienvenida'] === '¡Kuali!', 'debe exportar la traducción');
ok(packageData.textos['visor.test.contador'] === 'Mochi {n} tlahtolli', 'debe conservar variables');

const csv = Interfaz.crearCsv(Interfaz.filasCsv());
const parsed = Interfaz.parsearCsv(csv);
ok(parsed.meta.codigo === 'nah' && parsed.meta.nombre === 'Nāhuatl', 'debe recuperar metadatos desde CSV');
ok(parsed.textos['visor.test.ayuda'] === 'Toca {key} para continuar', 'debe recuperar traducciones desde CSV');

const semicolonCsv = [
  'texto_original;traduccion;donde_aparece;notas',
  '@codigo;wix;Datos;',
  '@nombre;Wixárika;Datos;',
  'visor.test.bienvenida;¡Kauka!;Inicio;'
].join('\r\n');
const parsedSemicolon = Interfaz.parsearCsv(semicolonCsv);
ok(parsedSemicolon.meta.codigo === 'wix', 'debe reconocer CSV separado por punto y coma');
ok(parsedSemicolon.textos['visor.test.bienvenida'] === '¡Kauka!', 'debe traducir el texto del CSV con punto y coma');

// CSV reexportado por Excel/Sheets: la columna clave está presente, pero quedó vacía.
const keyBlankCsv = [
  'texto_original,traduccion,donde_aparece,notas,clave',
  'Welcome,¡Bienvenida!,Inicio,,',
  '@codigo,nah,Metadatos,,',
  '@nombre,Nāhuatl,Metadatos,,'
].join('\r\n');
const parsedBlankKey = Interfaz.parsearCsv(keyBlankCsv);
ok(parsedBlankKey.textos['visor.test.bienvenida'] === '¡Bienvenida!',
  'debe recuperar la clave por la frase original cuando la quinta columna está vacía');

// Compatibilidad con la plantilla previa de cuatro columnas.
const oldCsv = [
  'texto_original,traduccion,donde_aparece,notas',
  'visor.test.bienvenida,¡Kuali!,Inicio,'
].join('\r\n');
const parsedOld = Interfaz.parsearCsv(oldCsv);
ok(parsedOld.textos['visor.test.bienvenida'] === '¡Kuali!',
  'debe seguir aceptando la plantilla previa de cuatro columnas');

// Todas las filas de metadatos deben conservar las cinco columnas del encabezado.
const exportedRows = Interfaz.filasCsv();
ok(exportedRows.every(row => row.length === exportedRows[0].length),
  'todas las filas del CSV deben conservar las cinco columnas');

// Si la frase española se repite en dos claves y la columna técnica se perdió,
// no se asigna la misma traducción a ambas: se informa como ambigua.
V_ES['visor.test.bienvenida.alias'] = 'Welcome';
const ambiguousCsv = [
  'texto_original,traduccion,donde_aparece,notas,clave',
  'Welcome,¡Bienvenida!,Inicio,,'
].join('\r\n');
const ambiguous = Interfaz.parsearCsv(ambiguousCsv);
ok(Object.keys(ambiguous.textos).length === 0 && ambiguous.desconocidos === 1,
  'no debe adivinar la clave cuando el texto español coincide con varias entradas');
delete V_ES['visor.test.bienvenida.alias'];

const invalid = Interfaz.plantilla();
invalid.meta.codigo = 'nah';
invalid.meta.nombre = 'Nāhuatl';
invalid.textos['visor.test.contador'] = 'Mochi tlahtolli';
Interfaz.propuesta = invalid;
let variablesRejected = false;
try { Interfaz.paquete(); } catch (e) { variablesRejected = /variables/.test(e.message); }
ok(variablesRejected, 'debe bloquear variables ausentes');

Interfaz.propuesta = proposal;
const report = I18n.instalar(JSON.stringify(packageData), false);
ok(report.n === 3 && report.raros === 0, 'el instalador del visor debe aceptar los paquetes creados por la plantilla');
const invalidPackage = { ...packageData, textos: {
  'visor.test.bienvenida': '¡Kuali!',
  'visor.test.contador': 'Mochi tlahtolli'
} };
const invalidReport = I18n.instalar(JSON.stringify(invalidPackage), false);
ok(invalidReport.n === 1 && invalidReport.raros === 1, 'el instalador debe descartar textos con variables incompatibles y conservar los válidos');

console.log('TODO OK: plantilla CSV, metadatos, separadores, progreso, variables y compatibilidad JSON.');
