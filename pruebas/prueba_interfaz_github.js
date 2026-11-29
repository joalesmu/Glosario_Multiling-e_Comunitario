// Prueba aislada del índice de idiomas publicados de GitHub.
const fs = require('fs');
const vm = require('vm');
const path = require('path');
const file = path.join(__dirname, '..', 'fuentes/visor/03_core.js');
const source = fs.readFileSync(file, 'utf8');
const start = source.indexOf('const I18n = {');
const end = source.indexOf(';\nconst _rellenarI', start);
if (start < 0 || end < 0) throw new Error('No se encontró I18n');
const i18nSource = source.slice(start, end + 1).replace('const I18n = {', 'globalThis.I18n = {');

const root = {innerHTML:'', querySelectorAll:()=>[]};
let manifest = null;
let packagePayload = null;
const sandbox = {
  FORMATO_INTERFAZ:'catalogo-lenguas-interfaz',
  IDIOMAS_GITHUB_BASE:'https://raw.githubusercontent.com/owner/repo/main/idiomas/',
  V_ES:{'visor.inicio':'Inicio'},
  LS:{get:(_k,d)=>d,set:()=>true,del:()=>{}},
  document:{documentElement:{lang:'es'},querySelectorAll:()=>[]},
  $:id=>id==='if-publicados'?root:null,
  _ih:(key,vars)=>key,
  _i:key=>key,
  esc:value=>String(value??'').replace(/[&<>"']/g,''),
  fetch:async url=>({ok:true,json:async()=>String(url).endsWith('lista.json')?manifest:packagePayload}),
  UI:{toast:()=>{},cerrarModal:()=>{},refrescar:()=>{}},
  Datos:{cabecera:()=>{}},
  Set, Object, String, Number, Math, Date, Intl, URL, Blob, FileReader:function(){},
  console
};
vm.createContext(sandbox);
vm.runInContext(i18nSource, sandbox);

const ok=(condition,message)=>{if(!condition)throw new Error(message);};
(async()=>{
  manifest={
    formato:'catalogo-lenguas-interfaz-lista',
    version:1,
    idiomas:[
      {codigo:'EN',nombre:'English',version:2,archivo:'en.json',avance:93},
      {codigo:'en',nombre:'Duplicado',version:1,archivo:'en-old.json',avance:20},
      {codigo:'nah',nombre:'Nāhuatl',version:1,archivo:'../nah.json',avance:100},
      {codigo:'es',nombre:'Español',version:1,archivo:'es.json',avance:100}
    ]
  };
  await sandbox.I18n.buscarPublicados();
  ok(sandbox.I18n.publicados.length===1,'descarta duplicados, rutas y español');
  ok(sandbox.I18n.publicados[0].codigo==='en','normaliza código');
  ok(sandbox.I18n.publicados[0].version===2&&sandbox.I18n.publicados[0].avance===93,'conserva versión y avance');
  ok(root.innerHTML.includes('English'),'muestra idioma publicado');

  packagePayload={
    formato:'catalogo-lenguas-interfaz',alcance:'visor',codigo:'en',nombre:'English',
    version:2,textos:{'visor.inicio':'Home'}
  };
  await sandbox.I18n.instalarPublicado('en', {disabled:false,textContent:''});
  ok(sandbox.I18n.instaladas.en?.textos?.['visor.inicio']==='Home',
     'instala localmente un paquete compatible');
  ok(sandbox.I18n.codigo==='en','activa el idioma instalado');

  // El índice y el paquete deben declarar la misma versión.
  packagePayload={...packagePayload,version:3};
  const before=sandbox.I18n.instaladas.en.version;
  await sandbox.I18n.instalarPublicado('en', {disabled:false,textContent:''});
  ok(sandbox.I18n.instaladas.en.version===before,
     'rechaza un paquete cuya versión no coincide con el índice');

  manifest={formato:'otro-indice',idiomas:[{codigo:'fr',nombre:'Français',version:1,archivo:'fr.json'}]};
  await sandbox.I18n.buscarPublicados();
  ok(sandbox.I18n.publicados.length===0,'rechaza índice de otro formato');
  console.log('TODO OK: índice GitHub, instalación, versión, duplicados, rutas y formato.');
})().catch(e=>{console.error(e);process.exitCode=1;});
