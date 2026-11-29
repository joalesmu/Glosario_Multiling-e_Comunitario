// Integración de Apps Script: validar el alcance "visor" al previsualizar e instalar.
const fs = require('fs');
eval(fs.readFileSync(process.argv[3], 'utf8')); // simulador_gas.js carga Codigo.gs desde argv[2]
const ss = T.SS;
const ok = (condition, message) => { if (!condition) throw new Error(message); };

T.setSheets([new T.Sheet('TEXTOS', [['clave','es'],['_nombre','Español']])]);

const visorKeys = Object.keys(T_VISOR);
const adminKey = Object.keys(T_ES).find(key => !Object.prototype.hasOwnProperty.call(T_VISOR, key) && !/\{\w+\}/.test(T_ES[key]));
const validKey = visorKeys.find(key => !/\{\w+\}/.test(T_ES[key]));
const variableKey = visorKeys.find(key => /\{\w+\}/.test(T_ES[key]));
ok(!!adminKey && !!validKey && !!variableKey, 'el diccionario debe contener ejemplos de visor y administración');

const payload = {
  formato: FORMATO_INTERFAZ,
  alcance: 'visor',
  codigo: 'hch',
  nombre: 'Wixárika',
  version: 1,
  traductores: 'Equipo de prueba',
  textos: {
    [validKey]: 'TRADUCCIÓN DE PRUEBA',
    [adminKey]: 'ESTE TEXTO ADMINISTRATIVO NO DEBE ENTRAR',
    [variableKey]: 'Traducción sin variable'
  }
};

const preview = interfazInstalar(JSON.stringify(payload), false, false);
ok(preview.alcance === 'visor', 'la vista previa conserva el alcance visor');
ok(preview.nuevos === 1, 'solo cuenta la clave válida del visor');
ok(preview.desconocidos === 1, 'rechaza una clave de administración fuera del alcance');
ok(preview.variables === 1, 'rechaza una traducción que elimina una variable');
ok(preview.total === visorKeys.length, 'el total se calcula solo con el inventario del visor');

const installed = interfazInstalar(JSON.stringify(payload), false, true);
const table = _leerTextos(ss);
ok(installed.aplicado === true, 'la instalación se confirma');
ok(table.cols.hch[validKey] === 'TRADUCCIÓN DE PRUEBA', 'la traducción válida del visor llega a TEXTOS');
ok(!table.cols.hch[adminKey], 'la clave administrativa no se escribió');
ok(!table.cols.hch[variableKey], 'la traducción con variable incorrecta no se escribió');

// Las exportaciones administrativas de alcance completo siguen pudiendo actualizar TEXTOS.
const fullPayload = {
  formato: FORMATO_INTERFAZ,
  alcance: 'completo',
  codigo: 'nah',
  nombre: 'Nāhuatl',
  version: 1,
  traductores: 'Equipo administrador',
  avala: 'Consejo de revisión',
  textos: {[adminKey]:'TRADUCCIÓN ADMINISTRATIVA'}
};
const fullPreview = interfazInstalar(JSON.stringify(fullPayload), false, false);
ok(fullPreview.alcance === 'completo' && fullPreview.nuevos === 1,
   'un paquete completo conserva permiso para traducir menús administrativos');
interfazInstalar(JSON.stringify(fullPayload), false, true);
const tableAfterFull = _leerTextos(ss);
ok(tableAfterFull.cols.nah[adminKey] === 'TRADUCCIÓN ADMINISTRATIVA',
   'el paquete completo sí puede escribir la clave administrativa');
ok(tableAfterFull.cols.nah['@traductores'] === 'Equipo administrador',
   'el paquete completo conserva los créditos de administración');

// Una propuesta posterior limitada al visor no sobrescribe esos metadatos.
const secondVisorKey = visorKeys.find(key => key !== validKey && !/\{\w+\}/.test(T_ES[key]));
const viewerFollowup = {
  formato: FORMATO_INTERFAZ, alcance: 'visor', codigo: 'nah', nombre: 'Nāhuatl', version: 2,
  traductores: 'Persona colaboradora', avala: 'Aval no revisado', licencia: 'Otra licencia',
  textos: {[secondVisorKey]:'OTRA TRADUCCIÓN DE PRUEBA'}
};
interfazInstalar(JSON.stringify(viewerFollowup), false, true);
const afterViewerFollowup = _leerTextos(ss);
ok(afterViewerFollowup.cols.nah['@traductores'] === 'Equipo administrador',
   'la propuesta del visor no sobrescribe los créditos existentes');
ok(afterViewerFollowup.cols.nah['@avala'] === 'Consejo de revisión',
   'la propuesta del visor no sobrescribe el aval existente');
ok(afterViewerFollowup.cols.nah[secondVisorKey] === 'OTRA TRADUCCIÓN DE PRUEBA',
   'la propuesta del visor sí puede completar nuevas cadenas del visor');

let badScopeRejected = false;
try {
  interfazInstalar(JSON.stringify({...payload, codigo:'nah', alcance:'otro'}), false, false);
} catch (_) { badScopeRejected = true; }
ok(badScopeRejected, 'rechaza un alcance desconocido');

console.log('TODO OK: importación visor restringida, placeholders y escritura en TEXTOS.');
