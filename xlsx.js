/* Small read-only OOXML importer. Local only; never transmits the workbook.
   Supported: ordinary unencrypted .xlsx files, stored or deflated ZIP entries. */
(function(){
const td=new TextDecoder('utf-8'), xml=s=>{const x=new DOMParser().parseFromString(s,'application/xml');if(x.querySelector('parsererror'))throw new Error('엑셀 XML을 읽을 수 없습니다.');return x}, tags=(el,t)=>Array.from(el.getElementsByTagNameNS('*',t)), first=(el,t)=>tags(el,t)[0], val=(r,k)=>String(r[k]??'').trim(), reCol=/^[A-Z]+/, C='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
async function unzip(buffer){
 const bv=new Uint8Array(buffer), dv=new DataView(buffer), files=new Map(), len=bv.length;
 let end=-1;for(let i=len-22;i>=Math.max(0,len-65557);i--)if(dv.getUint32(i,true)===0x06054b50){end=i;break}
 if(end<0)throw new Error('유효한 XLSX 압축 파일이 아닙니다. 암호화된 엑셀은 지원하지 않습니다.');
 const total=dv.getUint16(end+10,true);let pos=dv.getUint32(end+16,true);
 for(let i=0;i<total;i++){if(dv.getUint32(pos,true)!==0x02014b50)throw new Error('지원하지 않는 ZIP 구조입니다.');const flags=dv.getUint16(pos+8,true),method=dv.getUint16(pos+10,true),compressed=dv.getUint32(pos+20,true),size=dv.getUint32(pos+24,true),nl=dv.getUint16(pos+28,true),extra=dv.getUint16(pos+30,true),comment=dv.getUint16(pos+32,true),off=dv.getUint32(pos+42,true),name=td.decode(bv.slice(pos+46,pos+46+nl));if(flags&1)throw new Error('암호화된 엑셀은 지원하지 않습니다.');files.set(name,{method,compressed,size,off});pos+=46+nl+extra+comment}
 return async name=>{const f=files.get(name);if(!f)return null;if(f.size>50*1024*1024)throw new Error('엑셀 시트 크기가 너무 큽니다.');if(dv.getUint32(f.off,true)!==0x04034b50)throw new Error('잘못된 압축 항목입니다.');const p=f.off+30+dv.getUint16(f.off+26,true)+dv.getUint16(f.off+28,true),bytes=bv.slice(p,p+f.compressed);if(f.method===0)return td.decode(bytes);if(f.method!==8)throw new Error('지원하지 않는 압축 방식입니다.');try{return await new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text()}catch(e){throw new Error('이 브라우저는 XLSX 압축을 풀 수 없습니다. 최신 Chrome 또는 Edge에서 다시 시도해 주세요.')}};
}
function dirPath(target){const p=target.startsWith('/')?target.slice(1):'xl/'+target;const parts=[];for(const chunk of p.split('/')){if(chunk==='..')parts.pop();else if(chunk!=='.')parts.push(chunk)}return parts.join('/')}
async function readWorkbook(buffer){
 const get=await unzip(buffer), wr=await get('xl/workbook.xml'), rr=await get('xl/_rels/workbook.xml.rels');if(!wr||!rr)throw new Error('Excel 통합문서가 아닙니다.');
 const w=xml(wr), rel=Object.fromEntries(tags(xml(rr),'Relationship').map(x=>[x.getAttribute('Id'),dirPath(x.getAttribute('Target'))])), shared=await get('xl/sharedStrings.xml'), ss=shared?tags(xml(shared),'si').map(si=>tags(si,'t').map(x=>x.textContent).join('')):[];
 const sheets={};for(const s of tags(w,'sheet')){const name=s.getAttribute('name');if(!/소방용수시설|비상소화장치|골목길|고장용수|표지판|보호틀/.test(name))continue;const id=s.getAttributeNS(C,'id')||s.getAttribute('r:id'), content=await get(rel[id]);if(!content)continue;const rows=[];for(const r of tags(xml(content),'row')){const data={};for(const c of tags(r,'c')){const address=c.getAttribute('r')||'',column=address.match(reCol)?.[0],type=c.getAttribute('t'),v=first(c,'v')?.textContent;let text=type==='s'?ss[Number(v)]??'':type==='inlineStr'?tags(c,'t').map(t=>t.textContent).join(''):v??'';if(column&&text!=='')data[column]=text}if(Object.keys(data).length)rows.push({row:Number(r.getAttribute('r')),data})}sheets[name]=rows}
 return {sheets,date1904:first(w,'workbookPr')?.getAttribute('date1904')==='1'}
}
function isoDate(s,date1904=false){s=String(s||'').trim();if(!s)return '';const m=s.match(/^(\d{4})[.\/-](\d{1,2})[.\/-](\d{1,2})\.?$/);if(m){const y=+m[1],mo=+m[2],d=+m[3],dt=new Date(Date.UTC(y,mo-1,d));return dt.getUTCFullYear()===y&&dt.getUTCMonth()===mo-1&&dt.getUTCDate()===d?dt.toISOString().slice(0,10):''}const n=Number(s);if(Number.isFinite(n)&&n>=30000&&n<90000)return new Date((Math.floor(n)-(date1904?24107:25569))*864e5).toISOString().slice(0,10);return ''}
function classify(s){if(!s)return '미확인';if(/사용불가|통수불능|통수불량|고장|불량|이상있/.test(s))return '이상';if(/양호|이상없|정상/.test(s))return '정상';return '미확인'}
function facility(kind,r,source,year1904){
 const d=r.data, a=k=>val(d,k);const water=kind==='소방용수시설',box=kind==='비상소화장치';
 const num=a('B');const center=a(water?'L':box?'K':'I');const id=kind+'::'+num;
 const rawResult=a(water?'AD':box?'AM':'R'),dateRaw=water?a('AC'):box?a('AL'):'',date=isoDate(dateRaw,year1904);
 return {id,number:num,kind,type:water?a('C'):kind,center,address:a(water?'G':'F'),parcel:a(water?'H':'G'),location:a(water?'K':box?'J':'H'),lat:water?a('I'):box?a('H'):'',lon:water?a('J'):box?a('I'):'',owner:a(water?'AA':box?'AJ':'Q'),team:water?a('AB'):box?a('AK'):'',previousOwner:a(water?'Y':box?'AH':'P'),previousTeam:water?a('Z'):box?a('AI'):'',year:a(water?'O':box?'M':'J'),valve:water?a('M'):'',guard:water?a('N'):box?a('L'):'',sign:water?a('U'):'',pressure:water?a('Q'):box?a('O'):'',pipe:water?a('R'):box?a('P'):'',depth:water?a('P'):box?a('N'):'',installBy:water?a('V'):box?a('AA'):'',roadMark:water?a('W'):box?a('AF'):'',phone:a(water?'T':box?'R':'L'),region:box?a('S'):!water?a('M'):'',hose:box?a('X'):'',connection:box?a('U'):'',hydrantType:box?a('V'):'',notes:a(water?'X':box?'AG':'S'),lastStatus:classify(rawResult),lastDate:date,lastResult:rawResult,lastDateRaw:dateRaw,lastDefect:water?a('AE'):box?a('AN'):'',inspectionNotes:water?a('AF'):box?a('AO'):'',sourceSheet:source,sourceRow:r.row,raw:d};
}
async function parse(buffer,filename){
 const {sheets,date1904}=await readWorkbook(buffer),keys=Object.keys(sheets),data=[],history=[],repairs=[],warnings=[],seen=new Set();
 const kinds=[['소방용수시설',k=>k.includes('소방용수시설 세부')],['비상소화장치',k=>k.includes('비상소화장치')],['골목길소화기함',k=>k.includes('골목길')]];
 for(const [kind,pred] of kinds){const sheet=keys.find(pred);if(!sheet)continue;
  for(const r of sheets[sheet]){if(!/^\d+$/.test(val(r.data,'A'))||!val(r.data,'B'))continue;const f=facility(kind,r,sheet,date1904);if(seen.has(f.id)){warnings.push('중복 시설번호: '+f.number+' ('+sheet+' '+r.row+'행)');continue}seen.add(f.id);data.push(f);if(f.lastResult)history.push({id:'import-'+f.id,facilityId:f.id,date:f.lastDate,dateRaw:f.lastDateRaw,month:f.lastDate?f.lastDate.slice(0,7):'',result:f.lastStatus,rawResult:f.lastResult,inspector:f.owner,defect:f.lastDefect,note:f.inspectionNotes,imported:true})}
 }
 if(!data.length)throw new Error('지원하는 세부현황 시트 또는 시설번호를 찾을 수 없습니다. 첨부하신 원본 양식과 동일한 XLSX인지 확인하세요.');
 const repairSheet=keys.find(k=>k.includes('고장용수'));if(repairSheet)for(const r of sheets[repairSheet]){const d=r.data,a=k=>val(d,k);if(!/^\d+$/.test(a('A'))||!a('D'))continue;const center=a('B')==='해남'?'해남119안전센터':a('B')==='땅끝'?'땅끝119안전센터':a('B');const number=a('D'),done=a('T'),status=done?'완료일 기록':a('R')?'수리의뢰':'검토필요';repairs.push({id:'repair-import-'+r.row,facilityId:'',number,center,type:a('C'),address:a('E'),defect:a('N')||['F','G','H','I','J','K','L','M'].filter(k=>a(k)).map(k=>({F:'소화전 스핀들',G:'제수변 스핀들',H:'몸통파손',I:'통수불량',J:'일부파손',K:'누수',L:'매몰',M:'기타'})[k]+': '+a(k)).join(', '),usable:a('O'),date:isoDate(a('P'),date1904),dateRaw:a('P'),plan:a('Q'),requestDate:a('R'),agency:a('S'),completionDate:done,completionAgency:a('U'),status,imported:true,raw:d,sourceRow:r.row})}
 const summary=keys.find(k=>k.includes('총괄'));let sourceSummary={};if(summary){const row=sheets[summary].find(r=>val(r.data,'A')==='해남센터')||sheets[summary].find(r=>val(r.data,'A')==='합계');if(row)sourceSummary={total:val(row.data,'B'),hydrant:val(row.data,'C'),above:val(row.data,'D'),below:val(row.data,'E'),reservoir:val(row.data,'H'),tower:val(row.data,'I'),emergency:val(row.data,'J')}}
 const aux={};for(const key of keys.filter(k=>k==='표지판'||k==='보호틀'))aux[key]=sheets[key].map(r=>r.data);
 return {version:1,demo:false,facilities:data,inspections:history,repairs,meta:{filename,importedAt:new Date().toISOString(),sourceSummary,aux,warnings,sheets:keys}};
}
window.WaterXlsx={readWorkbook,parse,isoDate,classify};
})();
