const fs = require('fs');
const vm = require('vm');
const path = require('path');
const codePath = path.join(__dirname, '..', 'Codigo.gs');
const source = fs.readFileSync(codePath, 'utf8');
const match = source.match(/function _tScript\(\) \{[\s\S]*?\n\}\n(?=\n\/\*\* Deja la hoja TEXTOS)/);
if (!match) throw new Error('No se encontró _tScript()');
const sandbox = {
  _diccionario: () => ({ d: {
    'limpiar.seBorrarian': 'En el archivo «{archivo}» se quitarían {n} filas',
    'limpiar.escribe': 'Para confirmar, escribe {palabra}',
    'comun.error': 'Error: {m}',
    'prueba.html': 'Texto {valor}'
  } })
};
vm.runInNewContext(match[0] + '\nthis._tScript = _tScript;', sandbox);
const html = sandbox._tScript();
const script = html.match(/<script>([\s\S]*?)<\/script>/)[1];
vm.runInNewContext(script + `
  if (tt('limpiar.seBorrarian', {archivo:'Catálogo', n:46}) !== 'En el archivo «Catálogo» se quitarían 46 filas') throw new Error('Falló sustitución de archivo/n');
  if (th('limpiar.escribe', {palabra:'BORRAR'}) !== 'Para confirmar, escribe BORRAR') throw new Error('Falló sustitución de palabra');
  if (tt('comun.error', {m:'Permiso denegado'}) !== 'Error: Permiso denegado') throw new Error('Falló sustitución de mensaje de error');
  if (th('prueba.html', {valor:'<dato>'}) !== 'Texto &lt;dato&gt;') throw new Error('Falló escape HTML');
`, sandbox);
console.log('OK: parámetros y mensajes se sustituyen; el texto HTML se escapa.');
