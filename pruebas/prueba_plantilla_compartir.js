const fs=require('fs');const assert=require('node:assert/strict');
const src=fs.readFileSync(process.argv[2],'utf8');
const match=src.match(/function _sanearLibroComoPlantilla\(copia, op\) \{[\s\S]*?\n\}/);
assert(match,'Debe existir el saneador de plantillas');
const S={CONFIG:'CONFIGURACION',IDIOMAS:'IDIOMAS',REGLAS:'REGLAS',PALABRAS:'PALABRAS',TRADUCCIONES:'TRADUCCIONES',EQUIPO:'EQUIPO',HISTORIAL:'HISTORIAL',COPIAS:'COPIAS',AVISOS:'AVISOS',AUDIT:'AUDIT'};
const limpiar=['IDIOMAS','REGLAS','PALABRAS','TRADUCCIONES'];
const fn=new Function('CONFIG','HOJAS_LIMPIABLES','VERSION_ESTRUCTURA','_k','_s',match[0]+';return _sanearLibroComoPlantilla;')({SHEETS:S},()=>limpiar,'1.3',x=>String(x||'').trim().toLowerCase(),x=>String(x??''));
class Sheet{
  constructor(name,headers,rows){this.name=name;this.data=[headers,...rows];}
  getLastRow(){return this.data.length;}
  getLastColumn(){return Math.max(0,...this.data.map(r=>r.length));}
  getId(){return 'new-sheet-id';}
  getRange(r,c,nr=1,nc=1){const self=this;return{
    getValues(){return Array.from({length:nr},(_,i)=>Array.from({length:nc},(_,j)=>(self.data[r-1+i]||[])[c-1+j]??''));},
    clearContent(){for(let i=r-1;i<r-1+nr;i++)for(let j=c-1;j<c-1+nc;j++)if(self.data[i])self.data[i][j]='';return this;},
    setNumberFormat(){return this;},
    setValues(values){values.forEach((row,i)=>{while(self.data.length<r+i)self.data.push([]);row.forEach((v,j)=>{self.data[r-1+i][c-1+j]=v;});});return this;}
  };}
}
const sheets={
 CONFIGURACION:new Sheet('CONFIGURACION',['NOMBRE_PROYECTO','ID_CATALOGO','APPSHEET_APP_ID','API_TOKEN','URL_API','ID_CARPETA_RAIZ','VERSION_ESTRUCTURA','PLANTILLA','ID_HOJA'],[['Catálogo real','cat-id','app-id','secret','https://api','folder','1.3','','old-id']]),
 IDIOMAS:new Sheet('IDIOMAS',['id_idioma','nombre_propio','carpeta_audios','carpeta_videos','id_fuente_alfabeto'],[['wix','Wixárika','folder-a','folder-v','source-id']]),
 REGLAS:new Sheet('REGLAS',['id','buscar','reemplazar'],[['r1','+','ɨ']]),
 PALABRAS:new Sheet('PALABRAS',['id','texto'],[['p1','privado']]),
 TRADUCCIONES:new Sheet('TRADUCCIONES',['id','texto'],[['t1','privado']]),
 EQUIPO:new Sheet('EQUIPO',['correo'],[['persona@ej.mx']]),
 HISTORIAL:new Sheet('HISTORIAL',['evento'],[['privado']]),
 COPIAS:new Sheet('COPIAS',['nombre'],[['privado']]),
 AVISOS:new Sheet('AVISOS',['aviso'],[['privado']]),
 AUDIT:new Sheet('AUDIT',['dato'],[['privado']])
};
const libro={getSheetByName:n=>sheets[n]||null,getId:()=> 'new-sheet-id'};
fn(libro,{conservarLenguas:true,conservarAtajos:true});
const config=sheets.CONFIGURACION.data[1];
assert.equal(config[0],'');assert.equal(config[1],'');assert.equal(config[2],'');assert.equal(config[3],'');assert.equal(config[4],'');assert.equal(config[5],'');
assert.equal(config[6],'1.3');assert.equal(config[7],'Sí');assert.equal(config[8],'new-sheet-id');
assert.deepEqual(sheets.PALABRAS.data[1],['','']);
assert.deepEqual(sheets.TRADUCCIONES.data[1],['','']);
assert.equal(sheets.EQUIPO.data[1][0],'');
assert.equal(sheets.IDIOMAS.data[1][0],'wix');assert.equal(sheets.IDIOMAS.data[1][1],'Wixárika');
assert.equal(sheets.IDIOMAS.data[1][2],'');assert.equal(sheets.IDIOMAS.data[1][3],'');assert.equal(sheets.IDIOMAS.data[1][4],'');
assert.equal(sheets.REGLAS.data[1][1],'+');
console.log('OK: plantilla limpia, conserva estructura y elimina datos/conexiones sensibles');
