// Integración de la preparación de una hoja plantilla vacía sin modificar el catálogo real.
const fs=require('fs');eval(fs.readFileSync(process.argv[3],'utf8'));
const ss=T.SS;
const oldRangeMethod=T.Sheet.prototype.getRange;
T.Sheet.prototype.getRange=function(...args){const r=oldRangeMethod.apply(this,args);r.clearContent=function(){const values=r.getValues().map(row=>row.map(()=>''));return r.setValues(values);};return r;};
const ok=(c,m)=>{console.log((c?'✔ ':'✘ ')+m);if(!c)fallos++;};let fallos=0;
T.setSheets([new T.Sheet('Hoja 1')]);
instalarCatalogo({proyecto:'Catálogo de prueba',lenguas:[{nombre_propio:'Wixárika',codigo_iso:'wix',atajos:'+=ɨ'}],categorias:'casa',carpetas:false,clave:true});
_escribirConfig(ss,{APPSHEET_APP_ID:'app-real',CONTACTO_CORREO:'privado@ej.mx',ID_CARPETA_RAIZ:'folder-real'});_cfgMemo=null;
_agregar(_tabla(ss,'REGLAS'),[{id_idioma:readSheet(ss,'IDIOMAS')[0].id_idioma,buscar:'abc',reemplazar:'ɨ',tipo:'texto',orden:1,activa:true,aplica_a:'persona@ej.mx',coincidir_mayus:true,nota:'privado'}]);
_agregar(_tabla(ss,'PALABRAS'),[{id_palabra:'P-PRIVADA',estado:'Publicado'}]);
_agregar(_tabla(ss,'TRADUCCIONES'),[{id_traduccion:'T-PRIVADA',id_palabra:'P-PRIVADA',texto:'palabra privada',estado:'Publicado'}]);
const idOriginal=getAppConfig(ss).idCatalogo;
const snapshot=JSON.stringify({palabras:readSheet(ss,'PALABRAS'),traducciones:readSheet(ss,'TRADUCCIONES'),config:_configCruda(ss)});
const cloneSheets=ss.getSheets().map(sh=>new T.Sheet(sh.name,sh.getDataRange().getValues()));
const clone={
  getId:()=> 'sheet-template-1',getUrl:()=> 'https://docs.google.com/spreadsheets/d/sheet-template-1/edit',getName:()=> 'Taniuk plantilla',
  getSheetByName:n=>cloneSheets.find(sh=>sh.name===n)||null,getSheets:()=>cloneSheets,
  rename:n=>{clone.name=n;},
};
let shared='';
const sourceFile={getParents:()=>({hasNext:()=>false}),makeCopy:(name,folder)=>({getId:()=> 'sheet-template-1',setName:n=>{},setSharing:(a,p)=>{shared=a+':'+p;},setTrashed:v=>{throw new Error('La copia no debería ir a papelera.');}})};
const oldGetFile=DriveApp.getFileById;DriveApp.getFileById=id=>id===ss.getId()?sourceFile:oldGetFile(id);
const oldOpen=SpreadsheetApp.openById;SpreadsheetApp.openById=id=>id==='sheet-template-1'?clone:oldOpen(id);
const oldFlush=SpreadsheetApp.flush;SpreadsheetApp.flush=()=>{};
DriveApp.Access=DriveApp.Access||{ANYONE_WITH_LINK:'ANYONE_WITH_LINK'};DriveApp.Permission=DriveApp.Permission||{VIEW:'VIEW'};
const result=crearPlantillaComunidad({nombre:'Plantilla Wixárika',conservarLenguas:true,conservarAtajos:true,compartirEnlace:true});
const cfg=_configCruda(clone); 
ok(result.id==='sheet-template-1'&&result.compartida,'crea una hoja plantilla y activa lectura por enlace');
ok(cfg.PLANTILLA==='Sí'&&cfg.ID_HOJA==='sheet-template-1','marca plantilla y registra el ID de la hoja nueva');
ok(!cfg.APPSHEET_APP_ID&&!cfg.API_TOKEN&&!cfg.ID_CATALOGO&&!cfg.ID_CARPETA_RAIZ&&!cfg.CONTACTO_CORREO,'elimina identidad, credenciales, carpeta y contacto');
ok(readSheet(clone,'PALABRAS').every(row=>!Object.values(row).some(v=>String(v||'').trim()))&&readSheet(clone,'TRADUCCIONES').every(row=>!Object.values(row).some(v=>String(v||'').trim())),'elimina palabras y traducciones');
ok(readSheet(clone,'EQUIPO').every(row=>!Object.values(row).some(v=>String(v||'').trim())),'elimina equipo');
ok(readSheet(clone,'IDIOMAS').length===1&&readSheet(clone,'REGLAS_ESCRITURA').length>0,'conserva lenguas y atajos seleccionados');
ok(readSheet(ss,'PALABRAS').length===1&&readSheet(ss,'TRADUCCIONES').length===1&&getAppConfig(ss).idCatalogo===idOriginal,'el catálogo original conserva datos e identidad');
ok(shared==='L:V','el acceso de la plantilla es solo de lectura');
DriveApp.getFileById=oldGetFile;SpreadsheetApp.openById=oldOpen;SpreadsheetApp.flush=oldFlush;
console.log(fallos?'FALLOS '+fallos:'TODO OK: compartir app sin catálogo');
