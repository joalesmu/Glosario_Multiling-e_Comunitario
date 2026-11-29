// Prueba estática de compatibilidad de la interfaz 1.3.4.
// Ejecutar: node pruebas/prueba_compatibilidad_interfaz.js
const fs = require('fs');
const path = require('path');
const assert = require('assert');
const base = fs.readFileSync(path.join(__dirname, 'Codigo_1.3.3.gs'), 'utf8');
const code = fs.readFileSync(path.join(__dirname, '..', 'Codigo.gs'), 'utf8');
function match(src, re, label) {
  const m = src.match(re);
  assert(m, 'No se encontró el bloque contractual: ' + label);
  return m[0];
}
const contracts = [
  [/const CONFIG = \{[\s\S]*?\n\};/, 'CONFIG'],
  [/const VERSION_ESTRUCTURA = '[^']+';[\s\S]*?function _esquema\(\) \{[\s\S]*?\n\}\n\nfunction _encabezados/, '_esquema'],
  [/function doGet\(e\) \{[\s\S]*?\n\}/, 'doGet'],
  [/function doPost\(e\) \{[\s\S]*?\n\}/, 'doPost']
];
for (const [re,label] of contracts) assert.strictEqual(match(code,re,label), match(base,re,label), 'Cambió un bloque contractual: '+label);
for (const fn of ['uiTutorial','uiDiagnosticoEstructura','diagnosticoEstructuraDatos','uiGestionHojas','hojasVisibilidadListar','hojaCambiarVisibilidad']) {
  assert(new RegExp('function\\s+'+fn+'\\s*\\(').test(code), 'Falta función '+fn);
}
const registry = code.match(/const AYUDA_CATALOGO = \{([\s\S]*?)\n\};/);
assert(registry, 'Falta el registro de ayuda');
const helpKeys = [...registry[1].matchAll(/^\s{2}([A-Za-z][\w]+): \{/gm)].map(m => m[1]);
assert(helpKeys.length >= 35, 'Se esperaba ayuda contextual en las funciones principales');
for (const k of helpKeys) {
  if (['bienvenida','medios','ilustrar'].includes(k)) continue;
  const re = new RegExp("_ayudaFuncionPrimeraVez_\\('"+k+"'\\)");
  assert(re.test(code), 'No se encontró primera visita para '+k);
}
assert(code.includes('PropertiesService.getUserProperties()'), 'El estado de ayuda debe guardarse por usuario, no en las hojas');
assert(code.includes('function _ayudaFuncionPrimeraVez_(clave)'), 'Falta el gestor de primeras visitas');
assert(code.includes('function uiTutorial()'), 'Falta el tutorial');
assert(code.includes('function uiDiagnosticoEstructura()'), 'Falta diagnóstico solo lectura');
assert(code.includes('function uiGestionHojas()'), 'Falta el gestor individual de pestañas');
console.log('OK: CONFIG, esquema, endpoints, tutorial y ayudas contextuales verificados.');
