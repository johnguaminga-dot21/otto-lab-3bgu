/**
 * Registro de calificaciones de Otto Lab 3BGU.
 * Instalar como Apps Script vinculado a la hoja privada del docente.
 * Este receptor solo acepta identificación y nota (NO respuestas).
 * Antes de desplegar, ejecutar configurarRegistro() desde el editor.
 */
const TAB='Calificaciones 3BGU';
const VERSION='otto-lab-3bgu-v2';
const ORIGIN='https://johnguaminga-dot21.github.io';

function configurarRegistro(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss || !ss.getSheetByName(TAB))throw new Error('Abra la hoja privada que contiene la pestaña '+TAB);
  PropertiesService.getScriptProperties().setProperty('OTTO_SHEET_ID',ss.getId());
  Logger.log('Registro configurado para la pestaña '+TAB+'.');
}
function doGet(){
  return ContentService.createTextOutput(JSON.stringify({servicio:'Otto Lab 3BGU',version:VERSION,configurado:!!PropertiesService.getScriptProperties().getProperty('OTTO_SHEET_ID')})).setMimeType(ContentService.MimeType.JSON);
}
function normal(v){
  return String(v || '').trim().replace(/\s+/g,' ');
}
function identity(v){
  return normal(v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]/g,'');
}
function textCell(v){
  // Prevent spreadsheet formula injection from student-supplied values.
  return /^[=+\-@]/.test(v) ? "'"+v : v;
}
function idFor(fields){
  const key=VERSION+'|'+fields.map(identity).join('|');
  const digest=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,key,Utilities.Charset.UTF_8);
  return digest.slice(0,16).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');
}
function reply(id,ok,estado){
  const body=JSON.stringify({tipo:'otto-lab-registro-nota',id:id,ok:ok,estado:estado}).replace(/</g,'\\u003c');
  return HtmlService.createHtmlOutput('<!doctype html><meta charset="utf-8"><script>window.top.postMessage('+body+','+JSON.stringify(ORIGIN)+');<\/script>').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function doPost(e){
  let id='', lock;
  try{
    const raw=e && e.parameter && e.parameter.datos;
    if(typeof raw!=='string'||raw.length>2048)return reply(id,false,'datos_invalidos');
    const d=JSON.parse(raw);
    id=typeof d.id==='string'&&/^[a-f0-9]{32}$/.test(d.id)?d.id:'';
    if(!id||Object.keys(d).some(k=>!['id','nombres','apellidos','curso','paralelo','nota'].includes(k)))return reply(id,false,'datos_invalidos');
    const values=[d.nombres,d.apellidos,d.curso,d.paralelo], limits=[80,80,40,12];
    if(values.some((v,i)=>typeof v!=='string'||!identity(v)||normal(v).length>limits[i]))return reply(id,false,'datos_invalidos');
    const fields=values.map(normal);
    if(id!==idFor(fields))return reply(id,false,'identidad_invalida');
    if(typeof d.nota!=='number'||!Number.isFinite(d.nota)||d.nota<0||d.nota>10)return reply(id,false,'nota_invalida');
    // Six equally weighted items; only valid rounded grades are accepted.
    const score=Math.round(d.nota*6/10);
    const grade=Math.round(score*10/6*100)/100;
    if(Math.abs(d.nota-grade)>.02)return reply(id,false,'nota_invalida');
    const sheetId=PropertiesService.getScriptProperties().getProperty('OTTO_SHEET_ID');
    if(!sheetId)return reply(id,false,'registro_no_configurado');
    lock=LockService.getScriptLock();
    if(!lock.tryLock(15000))return reply(id,false,'registro_ocupado');
    const sheet=SpreadsheetApp.openById(sheetId).getSheetByName(TAB);
    if(!sheet)return reply(id,false,'registro_no_configurado');
    const last=sheet.getLastRow();
    if(last>1&&sheet.getRange(2,8,last-1,1).createTextFinder(id).matchEntireCell(true).findNext()){
      return reply(id,true,'ya_registrado'); // Never overwrite a previous grade.
    }
    const row=last+1;
    if(row>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),100);
    sheet.getRange(row,1,1,8).setValues([[row-1,...fields.map(textCell),grade,new Date(),id]]);
    sheet.getRange(row,6).setNumberFormat('0.00');
    sheet.getRange(row,7).setNumberFormat('dd/MM/yyyy HH:mm:ss');
    SpreadsheetApp.flush();
    return reply(id,true,'registrado');
  }catch(err){
    // Do not return private errors or student information.
    return reply(id,false,'error_registro');
  }finally{
    if(lock&&lock.hasLock())lock.releaseLock();
  }
}
