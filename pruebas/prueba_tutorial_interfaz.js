// Regresión de la nueva guía, notas de primera visita, diagnóstico y gestor de pestañas.
// Ejecutar mediante: node pruebas/prueba_tutorial_interfaz.js Codigo.gs pruebas/simulador_gas.js
const fs = require('fs');
eval(fs.readFileSync(process.argv[3], 'utf8'));
const assert = require('node:assert/strict');
const ss = T.SS;
const avisos = [];
ss.toast = (...args) => avisos.push(args);
const up = PropertiesService.getUserProperties();

// La bienvenida y la nota de función solo aparecen una vez por persona y catálogo.
_ayudaFuncionPrimeraVez_('panel');
assert.equal(avisos.length, 1, 'primera entrada muestra una nota');
assert.match(avisos[0][0], /panel/i, 'la nota incluye la función');
_ayudaFuncionPrimeraVez_('panel');
assert.equal(avisos.length, 1, 'no repite la nota ya vista');
_ayudaFuncionPrimeraVez_('editar');
assert.equal(avisos.length, 2, 'una función diferente tiene nota propia');
assert.equal(up.getProperty('CAT_GUIA_V1_' + ss.getId() + '_bienvenida'), '1');
assert.equal(up.getProperty('CAT_GUIA_V1_' + ss.getId() + '_panel'), '1');
assert.equal(up.getProperty('CAT_GUIA_V1_' + ss.getId() + '_editar'), '1');

// El tutorial es accesible y contiene el recorrido y la referencia por función.
const dialogs = [];
global.HtmlService = { createHtmlOutput: html => ({ html, setWidth(){return this;}, setHeight(){return this;}, setTitle(){return this;} }) };
const ui0 = SpreadsheetApp.getUi;
SpreadsheetApp.getUi = () => Object.assign(ui0(), { showModalDialog: (o, title) => dialogs.push({ html:o.html, title }) });
uiTutorial();
assert.equal(dialogs.length, 1);
assert.match(dialogs[0].html, /tutorial\.paso1|Prepara el catálogo/);
assert.match(dialogs[0].html, /Guía breve por función/);

// Diagnóstico no destructivo: informa estructura faltante sin cambiar las hojas.
const a = new T.Sheet('Hoja adicional', [['dato'], ['conservar']]);
const b = new T.Sheet('Otra hoja', [['valor']]);
T.setSheets([a,b]);
const before = JSON.stringify(T.sheets().map(x => x.d));
const d = diagnosticoEstructuraDatos();
assert.equal(d.adicionales.includes('Hoja adicional'), true);
assert.equal(d.correcto, false);
assert.equal(JSON.stringify(T.sheets().map(x => x.d)), before, 'el diagnóstico no cambia datos');

// Mostrar/ocultar una pestaña no toca sus celdas y evita dejar el libro sin pestañas visibles.
let vis = hojaCambiarVisibilidad('Hoja adicional', false);
assert.equal(vis.find(x => x.nombre === 'Hoja adicional').oculta, true);
assert.deepEqual(a.d, [['dato'], ['conservar']]);
assert.throws(() => hojaCambiarVisibilidad('Otra hoja', false), /última|ultima/i);
hojaCambiarVisibilidad('Hoja adicional', true);
assert.equal(a.isSheetHidden(), false);

// Las dos ventanas administrativas se pueden generar.
uiDiagnosticoEstructura();
uiGestionHojas();
assert.equal(dialogs.length, 3);
assert.match(dialogs[1].html, /solo lectura/i);
assert.match(dialogs[2].html, /Muestra u oculta pestañas/);
console.log('TODO OK: tutorial, primera visita, diagnóstico y visibilidad individual.');
