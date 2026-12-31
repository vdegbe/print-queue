import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import { parseCurageWorkbook, groupCurageAvis } from './curage-engine.js';
import { filledDocx, prepareTemplate, renderAvis } from './avis.js';
const $=s=>document.querySelector(s); let excelFile=null,templateFile=null,logoEntity=null,logoClient=null,generatedZip=null, generatedItems=[], preparedTemplate=null;
const update=()=>{$('#run').disabled=!(excelFile&&templateFile&&logoEntity&&logoClient)};
$('#excel').onchange=e=>{excelFile=e.target.files[0]||null;$('#excel-name').textContent=excelFile?excelFile.name:'Sélectionner un fichier .xlsx';update()};
$('#template').onchange=e=>{templateFile=e.target.files[0]||null;$('#template-name').textContent=templateFile?templateFile.name:'Sélectionner un fichier .docx';update()};
$('#logo-entity').onchange=e=>{logoEntity=e.target.files[0]||null;$('#logo-entity-name').textContent=logoEntity?logoEntity.name:'Sélectionner le logo Entité';update()};
$('#logo-client').onchange=e=>{logoClient=e.target.files[0]||null;$('#logo-client-name').textContent=logoClient?logoClient.name:'Sélectionner le logo Client';update()};
const safe=s=>String(s||'').replace(/[\\/:*?"<>|]+/g,' ').replace(/\s+/g,' ').trim();
const tick=()=>new Promise(resolve=>setTimeout(resolve,0));
const stamp=()=>{const d=new Date();return String(d.getDate()).padStart(2,'0')+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+d.getFullYear()+' '+String(d.getHours()).padStart(2,'0')+'-'+String(d.getMinutes()).padStart(2,'0')};
function afterPrint(){return new Promise(resolve=>{let done=false;const finish=()=>{if(done)return;done=true;window.removeEventListener('afterprint',finish);resolve()};window.addEventListener('afterprint',finish);window.print();setTimeout(finish,1500)})}
$('#download-all').onclick=()=>{if(!generatedZip)return;$('#format-info').textContent=generatedItems.length+' avis CURAGE VO, dans l’ordre du fichier Excel.';$('#format-dialog').showModal()};
$('#format-cancel').onclick=()=>$('#format-dialog').close();
$('#format-word').onclick=()=>{ $('#format-dialog').close();const url=URL.createObjectURL(generatedZip);const a=document.createElement('a');a.href=url;a.download='Avis_CURAGE_VO_IRP_'+stamp()+'.zip';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000)};
$('#format-pdf').onclick=async()=>{ $('#format-dialog').close();const btn=$('#download-all'),status=$('#status'),root=$('#print-root'),store=$('#style-store');btn.disabled=true;root.innerHTML='';store.innerHTML='';status.textContent='Préparation de l’impression : 0 sur '+generatedItems.length;
try{for(let i=0;i<generatedItems.length;i++){const item=generatedItems[i];status.textContent='Préparation de l’impression : '+(i+1)+' sur '+generatedItems.length+' — '+item.group.residence;const holder=document.createElement('div');const host=document.createElement('div');store.appendChild(host);const wrap=await renderAvis(preparedTemplate,item.row,holder,host);const page=document.createElement('div');page.className='vo-print-page';page.appendChild(wrap);root.appendChild(page);if(i%4===3)await tick()}
document.title='Avis CURAGE VO IRP '+stamp();status.textContent='Ouverture de la fenêtre d’impression…';await tick();await afterPrint();status.textContent='Les '+generatedItems.length+' avis ont été préparés pour l’impression ou l’enregistrement en PDF.';
}catch(e){status.textContent='Erreur pendant la préparation de l’impression : '+e.message;console.error(e)}finally{root.innerHTML='';store.innerHTML='';document.title='Colonne VO — Print Queue';btn.disabled=false}};
$('#run').onclick=async()=>{const btn=$('#run'),download=$('#download-all'),status=$('#status'),out=$('#results');btn.disabled=true;download.disabled=true;generatedZip=null;generatedItems=[];preparedTemplate=null;out.innerHTML='';
try{status.textContent='Lecture de la feuille MAJ du 25 novembre…';const wb=XLSX.read(await excelFile.arrayBuffer(),{type:'array',cellDates:true});const records=parseCurageWorkbook(wb);const groups=groupCurageAvis(records);if(!groups.length)throw Error('Aucun programme exploitable dans la feuille MAJ.');
status.textContent='Préparation du modèle et insertion des deux logos…';const tpl=await prepareTemplate(templateFile,{logoEntity,logoClient}),zip=new JSZip();preparedTemplate=tpl;let n=0;
for(const [index,g] of groups.entries()){const order=String(index+1).padStart(3,'0');const row={code:g.code,adresse1:g.residence,cp:g.town,dateLong:g.dateRanges.join(' / '),horaire:g.timeSlot||'08 H 30 à 16 H 30',adresse:g.addresses.join('\n')};generatedItems.push({group:g,row});const bytes=await filledDocx(tpl,row);zip.file('Avis CURAGE VO/'+order+' - '+safe(g.code)+' - '+safe(g.residence)+' - '+safe(g.dateRanges[0]||'date non precisee')+'.docx',bytes);n++;}
generatedZip=await zip.generateAsync({type:'blob'});download.disabled=false;
out.innerHTML='<p><b>'+n+' avis générés.</b></p>'+groups.map(g=>'<p>'+g.code+' – '+g.residence+' : '+g.addresses.length+' adresse(s) ; '+g.dateRanges.length+' date(s)</p>').join('');status.textContent='Génération terminée. Les avis sont numérotés dans l’ordre Excel. Clique sur « Imprimer / Télécharger tous les avis » pour choisir Word ou PDF.';
}catch(e){status.textContent='Erreur : '+e.message;console.error(e)}finally{btn.disabled=false}};