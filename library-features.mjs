import {clean,normalize} from './core.mjs?v=20261124-17';
import {acquisitionGrid} from './acquisitions.mjs?v=20261124-21';

export const ARCHIVABLE_SHEETS=['اقتناء - كتب','اقتناء - شخصيات','اقتناء - دور نشر'];
export function libraryExtras(data={}){return {researchArchive:structuredClone(data.researchArchive||[]),researchNotes:structuredClone(data.researchNotes||{}),digitalLibraries:structuredClone(data.digitalLibraries||[])};}
export function libraryContent(data){return [data.records,data.auxiliary,data.followupOptions||[],libraryExtras(data)];}
export function validateExtras(data){
 if(data.researchArchive!==undefined&&(!Array.isArray(data.researchArchive)||data.researchArchive.some(e=>!e||!clean(e.id)||!ARCHIVABLE_SHEETS.includes(e.sheetName)||!Array.isArray(e.headers)||!Array.isArray(e.values)||!clean(e.title))||new Set(data.researchArchive.map(e=>e.id)).size!==data.researchArchive.length))throw Error('بيانات الأرشيف غير صالحة.');
 if(data.researchNotes!==undefined&&(!data.researchNotes||typeof data.researchNotes!=='object'||Array.isArray(data.researchNotes)||Object.values(data.researchNotes).some(v=>typeof v!=='string')))throw Error('بيانات الملاحظات غير صالحة.');
 if(data.digitalLibraries!==undefined&&(!Array.isArray(data.digitalLibraries)||data.digitalLibraries.some(e=>!e||!clean(e.id)||!clean(e.name)||!validLibraryUrl(e.url))||new Set(data.digitalLibraries.map(e=>e.id)).size!==data.digitalLibraries.length))throw Error('روابط المكتبات الرقمية غير صالحة.');
 return data;
}
export function validLibraryUrl(value){try{const url=new URL(clean(value));return ['https:','http:'].includes(url.protocol)&&!url.username&&!url.password;}catch{return false;}}
export function normalizeLibraryUrl(value){let text=clean(value);if(!/^[a-z][a-z\d+.-]*:/i.test(text))text='https://'+text;if(!validLibraryUrl(text))throw Error('أدخل رابطًا صحيحًا يبدأ بـ https:// أو http://.');return new URL(text).href;}
export function researchItem(library,sheetName,rowIndex){const sheet=library.auxiliary.find(s=>s.name===sheetName),grid=acquisitionGrid(sheet),item=grid.items.find(r=>r.rowIndex===rowIndex);if(!item)throw Error('لم يعد هذا المبحث موجودًا في القائمة.');return {sheet,grid,item};}
export function researchIdentity(sheetName,grid,item){const author=grid.headers.indexOf('الكاتب'),parts=[normalize(item.values[grid.keyIndex]),author<0?'':normalize(item.values[author])],matches=r=>normalize(r.values[grid.keyIndex])===parts[0]&&(author<0?'':normalize(r.values[author]))===parts[1],ordinal=grid.items.filter(r=>r.rowIndex<item.rowIndex&&matches(r)).length;return JSON.stringify([sheetName,...parts,ordinal]);}
export function researchNote(library,sheetName,rowIndex){const {grid,item}=researchItem(library,sheetName,rowIndex),column=grid.headers.findIndex(h=>h.includes('ملاحظات'));return column>=0?String(item.values[column]??''):String(library.researchNotes?.[researchIdentity(sheetName,grid,item)]||'');}
export function withResearchNote(library,sheetName,rowIndex,text){const next={...library,...libraryExtras(library),auxiliary:structuredClone(library.auxiliary)},{sheet,grid,item}=researchItem(next,sheetName,rowIndex),column=grid.headers.findIndex(h=>h.includes('ملاحظات'));if(column>=0)sheet.rows[rowIndex][grid.followIndex+column]=String(text)||null;else{const key=researchIdentity(sheetName,grid,item);if(text)next.researchNotes[key]=String(text);else delete next.researchNotes[key];}return next;}
export function rekeyResearchNotes(previous,next,sheetName){
 const before=acquisitionGrid(previous.auxiliary.find(s=>s.name===sheetName)),after=acquisitionGrid(next.auxiliary.find(s=>s.name===sheetName));if(before.headers.some(h=>h.includes('ملاحظات')))return next;
 const notes={...(next.researchNotes||{})},byRow=new Map(before.items.map(item=>[item.rowIndex,previous.researchNotes?.[researchIdentity(sheetName,before,item)]]));
 before.items.forEach(item=>delete notes[researchIdentity(sheetName,before,item)]);
 after.items.forEach(item=>{const value=byRow.get(item.rowIndex);if(value)notes[researchIdentity(sheetName,after,item)]=value;});return {...next,researchNotes:notes};
}
export function archiveResearch(library,sheetName,rowIndex,{id,at,reason='archived',catalogId=null}={}){
 if(!ARCHIVABLE_SHEETS.includes(sheetName))throw Error('الأرشيف متاح للكتب والشخصيات ودور النشر.');
 if(!id||library.researchArchive?.some(e=>e.id===id))throw Error('تعذّر إنشاء رقم الأرشيف.');
 const next={...library,...libraryExtras(library),auxiliary:structuredClone(library.auxiliary)},{sheet,grid,item}=researchItem(next,sheetName,rowIndex),note=researchNote(next,sheetName,rowIndex),key=researchIdentity(sheetName,grid,item);
 next.researchArchive.push({id,sheetName,title:clean(item.values[grid.keyIndex]),headers:[...grid.headers],values:structuredClone(item.values),sourceRowIndex:rowIndex,note,archivedAt:at||new Date().toISOString(),reason,catalogId});
 grid.headers.forEach((_,i)=>sheet.rows[rowIndex][grid.followIndex+i]=null);delete next.researchNotes[key];return rekeyResearchNotes(library,next,sheetName);
}
export function restoreResearch(library,id){
 const next={...library,...libraryExtras(library),auxiliary:structuredClone(library.auxiliary)},entry=next.researchArchive.find(e=>e.id===id);if(!entry)throw Error('المبحث غير موجود في الأرشيف.');
 const sheet=next.auxiliary.find(s=>s.name===entry.sheetName),grid=acquisitionGrid(sheet);if(!sheet||!grid.headers.length)throw Error('قائمة المبحث غير موجودة؛ استورد ملف المكتبة الكامل أولًا.');
 const keyName=grid.headers[grid.keyIndex],keyValue=entry.values[entry.headers.indexOf(keyName)],author=grid.headers.indexOf('الكاتب'),oldAuthor=entry.headers.indexOf('الكاتب');
 if(grid.items.some(r=>normalize(r.values[grid.keyIndex])===normalize(keyValue)&&(author<0||normalize(r.values[author])===normalize(entry.values[oldAuthor]))))throw Error('يوجد مبحث بهذا الاسم في القائمة بالفعل. لم تُكرّر الاستعادة.');
 const empty=r=>!r||grid.headers.every((_,i)=>!clean(r[grid.followIndex+i]));let rowIndex=entry.sourceRowIndex;
 if(!Number.isInteger(rowIndex)||rowIndex<=grid.headerRow||!empty(sheet.rows[rowIndex])){rowIndex=Math.max(grid.headerRow+1,...grid.items.map(r=>r.rowIndex+1));while(!empty(sheet.rows[rowIndex]))rowIndex++;}
 while(sheet.rows.length<=rowIndex)sheet.rows.push([]);sheet.rows[rowIndex]||=[];
 grid.headers.forEach((h,i)=>{const old=entry.headers.indexOf(h);sheet.rows[rowIndex][grid.followIndex+i]=old<0?null:entry.values[old]??null;});
 next.researchArchive=next.researchArchive.filter(e=>e.id!==id);
 return withResearchNote(next,entry.sheetName,rowIndex,entry.note||'');
}
export function nextCatalogId(records){let id=Math.max(0,...records.map(r=>Number(clean(r.id))).filter(Number.isSafeInteger))+1;const ids=new Set(records.map(r=>normalize(r.id)));while(ids.has(String(id)))id++;return String(id);}
export function catalogSeed(library,sheetName,rowIndex){if(sheetName!=='اقتناء - كتب')throw Error('النقل للفهرس متاح للكتب فقط.');const {grid,item}=researchItem(library,sheetName,rowIndex),get=label=>{const i=grid.headers.indexOf(label);return i<0?'':clean(item.values[i]);};return {material:'كتاب',title:get('الكتاب'),author:get('الكاتب'),publisher:get('الدار'),notes:researchNote(library,sheetName,rowIndex),researchOrigin:{sheetName,headers:[...grid.headers],values:structuredClone(item.values)}};}



// The exact tab icon published by Riwaq, recolored without changing its shape.
const RIWAQ_TAB_ICON="data:image/svg+xml,"+encodeURIComponent("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'><rect width='64' height='64' rx='14' fill='#171717'/>\n<path d='M12 56 V30 C12 19 21 12 32 7 C43 12 52 19 52 30 V56 Z' fill='none' stroke='#ffffff' stroke-width='6' stroke-linejoin='round'/><rect x='19' y='30' width='7' height='20' rx='1.2' fill='#ffffff'/><rect x='28' y='24' width='7' height='26' rx='1.2' fill='#ffffff'/><rect x='39' y='31' width='7' height='19' rx='1.2' fill='#ffffff' transform='rotate(-12 39 50)'/></svg>");
export function siteIconSources(value){
 const url=new URL(value),origin=url.origin,sources=[];
 if(url.hostname==='riwaqalkutub.com'||url.hostname.endsWith('.riwaqalkutub.com'))sources.push(RIWAQ_TAB_ICON,origin+'/static/favicon.svg');
 sources.push(origin+'/favicon.svg',origin+'/favicon.ico',origin+'/icon.svg',origin+'/static/favicon.svg',origin+'/apple-touch-icon.png');
 return [...new Set(sources)];
}
