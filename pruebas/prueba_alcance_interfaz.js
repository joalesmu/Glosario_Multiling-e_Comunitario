// Prueba aislada: una propuesta "visor" solo puede modificar T_VISOR.
const fs = require('fs');
const vm = require('vm');
const file = process.argv[2] || require('path').join(__dirname, '..', 'Codigo.gs');
const source = fs.readFileSync(file, 'utf8');

function block(startToken, nextToken) {
  const start = source.indexOf(startToken);
  if (start < 0) throw new Error('No se encontró ' + startToken);
  const end = source.indexOf(nextToken, start);
  if (end < 0) throw new Error('No se encontró el fin de ' + startToken);
  return source.slice(start, end);
}
const scope = block('function _alcanceInterfaz(paquete) {',
                    '\n\n/** Variables de sustitución');
const vars = block('function _variablesInterfaz(texto) {',
                   '\n\n/**\n * Instala');
const sandbox = {
  T_VISOR: {'visor.bienvenida':'Bienvenido', 'visor.ayuda':'Pulsa {tecla}'},
  T_ES: {'visor.bienvenida':'Bienvenido', 'visor.ayuda':'Pulsa {tecla}', 'interfaz.guardar':'Guardar'},
  _s: x => String(x == null ? '' : x).trim(),
  tx: () => 'archivo no válido',
  Set, Object, String, Error
};
vm.runInNewContext(scope + '\n' + vars, sandbox);
const ok = (condition, message) => { if (!condition) throw new Error(message); };

const visor = sandbox._alcanceInterfaz({alcance:'visor'});
ok(visor.alcance === 'visor', 'identifica alcance visor');
ok(visor.permitidas.has('visor.bienvenida'), 'admite textos de visor');
ok(!visor.permitidas.has('interfaz.guardar'), 'bloquea textos administrativos');
const completo = sandbox._alcanceInterfaz({alcance:'completo'});
ok(completo.permitidas.has('interfaz.guardar'), 'el paquete completo admite menús administrativos');
const legacy = sandbox._alcanceInterfaz({});
ok(legacy.alcance === 'completo', 'mantiene compatibilidad con paquetes anteriores sin alcance');
let rechazado = false;
try { sandbox._alcanceInterfaz({alcance:'otro'}); } catch (_) { rechazado = true; }
ok(rechazado, 'rechaza alcances desconocidos');
ok(sandbox._variablesInterfaz('Pulsa {tecla}') === sandbox._variablesInterfaz('Press {tecla}'),
   'conserva variables con el mismo nombre');
ok(sandbox._variablesInterfaz('Pulsa {tecla}') !== sandbox._variablesInterfaz('Press'),
   'detecta variables eliminadas');
console.log('TODO OK: alcance restringido, compatibilidad y validación de variables.');
