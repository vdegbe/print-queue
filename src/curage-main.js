import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { parseCurageWorkbook, groupCurageAvis } from './curage-engine.js';
import { filledDocx, prepareTemplate } from './avis.js';
const $=s=>document.querySelector(s); let excelFile=null,templateFile=null,logoEntity=null,logoClient=null,generatedZip=null;
const update=()=>{$('#run').disabled=!(excelFile&&templateFile&&logoEntity&&logoClient)};
$('#excel').onchange=e=>{excelFile=e.target.files[0]||null;$('#excel-name').textContent=excelFile?excelFile.name:'Sélectionner un fichier .xlsx';update()};
$('#template').onchange=e=>{templateFile=e.target.files[0]||null;$('#template-name').textContent=templateFile?templateFile.name:'Sélectionner un fichier .docx';update()};
$('#logo-entity').onchange=e=>{logoEntity=e.target.files[0]||null;$('#logo-entity-name').textContent=logoEntity?logoEntity.name:'Sélectionner le logo Entité';update()};
$('#logo-client').onchange=e=>{logoClient=e.target.files[0]||null;$('#logo-client-name').textContent=logoClient?logoClient.name:'Sélectionner le logo Client';update()};
const safe=s=>String(s||'').replace(/[\\/:*?"<>|]+/g,' ').replace(/\s+/g,' ').trim();
$('#download-all').onclick=()=>{if(!generatedZip)return;const url=URL.createObjectURL(generatedZip);const a=document.createElement('a');a.href=url;a.download='Avis_CURAGE_VO_IRP_ORDRE_EXCEL.zip';a.click();setTimeout(()=>URL.revokeObjectURL(url),60000)};\n$('#run').onclick=async()=>{const btn=$('#run'),download=$('#download-all'),status=$('#status'),out=$('#results');btn.disabled=true;download.disabled=true;generatedZip=null;out.innerHTML='';
try{status.textContent='Lecture de la feuille MAJ du 25 novembre…';const wb=XLSX.read(await excelFile.arrayBuffer(),{type:'array',cellDates:true});const records=parseCurageWorkbook(wb);const groups=groupCurageAvis(records);if(!groups.length)throw Error('Aucun programme exploitable dans la feuille MAJ.');
status.textContent='Préparation du modèle et insertion des deux logos…';const tpl=await prepareTemplate(templateFile,{logoEntity,logoClient}),zip=new JSZip();let n=0;
for(const [index,g] of groups.entries()){const order=String(index+1).padStart(3,'0');const row={code:g.code,adresse1:g.residence,cp:g.town,dateLong:g.dateRanges.join(' / '),horaire:g.timeSlot||'08 H 30 à 16 H 30',adresse:g.addresses.join('\n')};const bytes=await filledDocx(tpl,row);zip.file('Avis CURAGE VO/'+order+' - '+safe(g.code)+' - '+safe(g.residence)+' - '+safe(g.dateRanges[0]||'date non precisee')+'.docx',bytes);n++;}
generatedZip=await zip.generateAsync({type:'blob'});download.disabled=false;
out.innerHTML='<p><b>'+n+' avis générés.</b></p>'+groups.map(g=>'<p>'+g.code+' – '+g.residence+' : '+g.addresses.length+' adresse(s) ; '+g.dateRanges.length+' date(s)</p>').join('');status.textContent='Génération terminée. Les avis sont numérotés dans l’ordre Excel. Clique sur « Télécharger tous les avis dans l’ordre » pour récupérer le ZIP.';
}catch(e){status.textContent='Erreur : '+e.message;console.error(e)}finally{btn.disabled=false}};