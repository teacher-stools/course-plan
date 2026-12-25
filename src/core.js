// ── 讀取系統報告、依範本巨集「課規表」的規則整理、產生 Excel ──
const xesc=s=>String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const colName=n=>{let s='';while(n>0){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26)}return s};
const colNum=s=>[...s].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
const circled=n=>n<=20?String.fromCharCode(0x245f+n):n<=35?String.fromCharCode(0x3250+n-20):n<=50?String.fromCharCode(0x32b0+n-35):`(${n})`;

class UserError extends Error{}

async function readWorkbook(buf){
  let zip;
  try{zip=await JSZip.loadAsync(buf)}catch{throw new UserError('這個檔案打不開。請選系統下載的 .xlsx 檔；如果是舊的 .xls，請先用 Excel 另存成 .xlsx。')}
  const xml=async p=>{const f=zip.file(p);return f?new DOMParser().parseFromString(await f.async('string'),'application/xml'):null};
  const els=(n,t)=>[...n.getElementsByTagNameNS('*',t)];
  // 略過注音標示（rPh），只取儲存格看得到的文字
  const text=n=>els(n,'t').filter(t=>t.parentNode.localName!=='rPh').map(t=>t.textContent).join('');
  const wb=await xml('xl/workbook.xml'),rel=await xml('xl/_rels/workbook.xml.rels');
  if(!wb||!rel)throw new UserError('這不是 Excel 檔。請選系統下載的 .xlsx 檔。');
  const target={};els(rel,'Relationship').forEach(r=>target[r.getAttribute('Id')]=r.getAttribute('Target'));
  const ssx=await xml('xl/sharedStrings.xml'),ss=ssx?els(ssx,'si').map(text):[];
  const out=[];
  for(const s of els(wb,'sheet')){
    const id=s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');
    const t=target[id];if(!t)continue;
    const doc=await xml(t.startsWith('/')?t.slice(1):'xl/'+t);if(!doc)continue;
    const rows={};
    for(const c of els(doc,'c')){
      const m=/^([A-Z]+)(\d+)$/.exec(c.getAttribute('r')||'');if(!m)continue;
      const type=c.getAttribute('t'),v=els(c,'v')[0];
      let val=type==='s'?ss[+v?.textContent]:type==='inlineStr'?text(c):v?.textContent;
      val=(val??'').trim();
      if(val!=='')(rows[+m[2]]??={})[colNum(m[1])]=val;
    }
    out.push({name:s.getAttribute('name'),rows});
  }
  return out;
}

// "*****42680王小明 (5年級)" → "王小明"（範本公式固定取 3 個字，四個字的名字會被切掉，這裡取完整姓名）
function studentName(raw){
  const s=raw.replace(/\s*[（(][^（()）]*[)）]\s*$/,'').trim();
  return s.replace(/^[A-Za-z]?\*+[A-Za-z0-9*]{0,5}/,'').trim()||s;
}

function parseReport(sheets){
  const grades=[];let title='';
  for(const s of sheets){
    const nums=Object.keys(s.rows).map(Number).sort((a,b)=>a-b);
    const h=nums.slice(0,10).find(r=>Object.values(s.rows[r]).includes('基本學習內容'));
    if(!h)continue;
    const top=s.rows[h],find=t=>+Object.keys(top).find(c=>top[c].replace(/\s/g,'')===t)||0;
    const cNo=find('題號');if(!cNo)continue;               // 「統計表」用的是「序號」，不是逐題資料
    const sub=s.rows[h+1]||{},cStat=find('檢測狀況統計');
    if(!cStat)continue;
    const subAt=re=>+Object.keys(sub).find(c=>re.test(sub[c]))||0;
    const cO=subAt(/^[ＯOo○]$/),cX=subAt(/^[ＸXx╳✕]$/),cT=subAt(/^合計$/);
    if(!cO||!cX||!cT)continue;
    const cB=find('基本學習內容'),cC=find('學習表現/學習內容'),cF=find('評量重點');
    let cols=Object.keys(top).map(Number).filter(c=>c>cT).sort((a,b)=>a-b);
    const body=nums.filter(r=>r>h+1&&/^\d+$/.test(s.rows[r][cNo]||'')&&s.rows[r][cB]);
    cols=cols.filter(c=>body.some(r=>s.rows[r][c]));
    if(!body.length||!cols.length)continue;
    title=title||nums.filter(r=>r<h).map(r=>Object.values(s.rows[r])[0]).find(Boolean)||'';
    grades.push({
      name:s.name,students:cols.map(c=>studentName(top[c])),
      items:body.map(r=>{const v=s.rows[r];return{
        no:+v[cNo],content:v[cB],detail:(v[cC]||'').replace(/<br\s*\/?>/gi,'\n'),focus:v[cF]||'',
        ok:+(v[cO]||0),ng:+(v[cX]||0),total:+(v[cT]||0),marks:cols.map(c=>v[c]||'')}})
    });
  }
  if(!grades.length){
    if(sheets.some(s=>/課程規畫表/.test(s.name)))throw new UserError('這是課程規畫表，不是測驗報告。請選從評量系統下載的「特定學生測驗報告」。範本不用上傳，已經放在這個網頁裡。');
    throw new UserError('檔案裡找不到逐題的測驗結果。請確認下載的是評量系統的「特定學生測驗報告」，裡面要有「5年級」這類工作表。');
  }
  const m=/(\d{4})(\d{2})\s*(\S+)/.exec(title);
  return{title,subject:subjectOf(m?m[3]:title),grades};
}

// ── 產生 Excel ──
// 標楷體是等寬字：全形字寬＝字級，半形字寬＝一半。照 Excel 的換行方式算出需要幾行，列高就不用再手動調
function wrapLines(text,colPx,pt=10){
  const em=pt*4/3,max=colPx-7;let total=0;
  for(const para of String(text||'').split('\n')){
    let n=1,w=0,prev=0;
    for(const tok of para.match(/[\x21-\x7e]+|\s|[^\x00-\x7f]/g)||[]){
      let tw=[...tok].reduce((a,ch)=>a+(ch.charCodeAt(0)<128?em/2:em),0);
      if(w+tw>max){
        // 標點不能放在行首，會把前一個字一起帶到下一行
        const carry=/^[，。、：；！？）」』】》]/.test(tok)?prev:0;
        n++;w=carry;
        while(tw>max){n++;tw-=max}
      }
      w+=tw;prev=tw;
    }
    total+=n;
  }
  return total;
}
const textHeight=(text,px,pt=10)=>wrapLines(text,px,pt)*pt*1.42+8;
// 學年度：8 月到隔年 1 月是第一學期，2 月到 7 月是第二學期
function currentTerm(d=new Date()){const y=d.getFullYear()-1911,m=d.getMonth()+1;return m>=8?{year:y,term:1}:m===1?{year:y-1,term:1}:{year:y-1,term:2}}
const cellS=(ref,s,v)=>v===''||v==null?`<c r="${ref}" s="${s}"/>`:typeof v==='number'?`<c r="${ref}" s="${s}"><v>${v}</v></c>`:`<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xesc(v)}</t></is></c>`;
const HEAD='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

// A4 直式扣掉邊界的寬度是 746px；直接算好縮放比例，不用 Excel 的自動縮放。欄寬 1 = 8px，留 3% 餘裕
const printScale=ws=>Math.max(10,Math.min(100,Math.floor(746*97/(ws.reduce((a,b)=>a+b,0)*8))));
function planSheet({title,stratN,resN,students,items,selected,unitRange,diffRange,noteRange,focus,note,optSheet}){
  const n=students.length,L=7+n,c=i=>colName(i);           // 1-7 固定欄，之後是學生，再來 4 欄日期、策略、教材、困難
  const last=L+(note?8:7),D='教學日期/缺席學生座號/教師簽名';
  // 欄寬（像素），依 A4 直式安排；Excel 欄寬＝像素÷8
  const W={no:28,B:104,C:200,D:80,cnt:23,sum:28,stu:26,date:54,P:68,Q:68,R:80,...(focus&&{B:84,C:140,D:150,date:50,P:72,Q:80,R:84}),...(note&&{B:76,D:80,P:92,Q:68,R:72,S:62})};
  const w=[[1,1,W.no],[2,2,W.B],[3,3,W.C],[4,4,W.D],[5,6,W.cnt],[7,7,W.sum],[8,L,W.stu],[L+1,L+4,W.date],[L+5,L+5,W.P],[L+6,L+6,W.Q],[L+7,L+7,W.R],...(note?[[last,last,W.S]]:[])].map(([a,b,x])=>[a,b,x/8]);
  let r1=cellS('A1',27,title);for(let i=2;i<=L;i++)r1+=cellS(c(i)+1,28);
  for(let i=1;i<=4;i++)r1+=cellS(c(L+i)+1,29,D);
  r1+=cellS(c(L+5)+1,focus?33:23,'教學策略: ')+cellS(c(L+6)+1,25,'教材、資源或使用平台:')+cellS(c(L+7)+1,26,'學習困難說明\n(教學後)')+(note?cellS(c(last)+1,32,'教材使用補充說明'):'');
  const h2=['題號','基本學習內容','學習表現/學習內容',focus?'教學重點':'現今單元','學生表現○','學生表現╳','合計'],st=[1,2,2,focus?2:3,4,4,5];
  let r2=h2.map((t,i)=>cellS(c(i+1)+2,st[i],t)).join('')+students.map((t,i)=>cellS(c(8+i)+2,5,circled(i+1)+t)).join('');
  for(let i=1;i<=last-L;i++)r2+=cellS(c(L+i)+2,i===4?30:24);
  const longest=Math.max(3,...students.map(t=>[...t].length+1));
  let body=`<row r="1" ht="20.25" customHeight="1">${r1}</row><row r="2" ht="${Math.max(96,longest*17.5+6)}" customHeight="1">${r2}</row>`;
  items.forEach((it,k)=>{
    const r=k+3,x=it.fill,j=a=>(a||[]).join('\n');
    const ht=Math.max(60,textHeight(it.content,W.B),textHeight(it.detail,W.C),textHeight(j(x.unit),W.D),textHeight(j(x.strategy),W.P),textHeight(j(x.resource),W.Q),textHeight(j(x.diff),W.R),note?textHeight(j(x.note),W.S):0);
    body+=`<row r="${r}" ht="${Math.min(409,Math.ceil(ht))}" customHeight="1">`+
      cellS('A'+r,6,it.no)+cellS('B'+r,7,it.content)+cellS('C'+r,7,it.detail)+cellS('D'+r,31,j(x.unit))+
      cellS('E'+r,9,it.ok)+cellS('F'+r,9,it.ng)+cellS('G'+r,9,it.total)+
      it.marks.map((m,i)=>cellS(c(8+i)+r,10,m)).join('')+
      [1,2,3,4].map(i=>cellS(c(L+i)+r,11)).join('')+
      cellS(c(L+5)+r,31,j(x.strategy))+cellS(c(L+6)+r,31,j(x.resource))+cellS(c(L+7)+r,31,j(x.diff))+(note?cellS(c(last)+r,31,j(x.note)):'')+'</row>';
  });
  const end=Math.max(3,items.length+2);
  const dv=(col,f)=>`<dataValidation type="list" errorStyle="information" allowBlank="1" sqref="${col}3:${col}${end}"><formula1>${f}</formula1></dataValidation>`;
  const dvs=[[c(L+5),`'${optSheet}'!`+'$A$2:$A$'+(stratN+1)],[c(L+6),`'${optSheet}'!`+'$B$2:$B$'+(resN+1)],[c(L+7),diffRange]];
  if(note&&noteRange)dvs.push([c(last),noteRange]);
  if(unitRange)dvs.push(['D',unitRange]);
  const merges=['A1:'+c(L)+1,...Array.from({length:last-L},(_,k)=>k+1).map(i=>`${c(L+i)}1:${c(L+i)}2`)];
  return HEAD+`<worksheet ${NS}><dimension ref="A1:${c(last)}${end}"/><sheetViews><sheetView ${selected?'tabSelected="1" ':''}workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A3" sqref="A3"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${w.map(([a,b,x])=>`<col min="${a}" max="${b}" width="${x}" customWidth="1"/>`).join('')}</cols><sheetData>${body}</sheetData><mergeCells count="${merges.length}">${merges.map(m=>`<mergeCell ref="${m}"/>`).join('')}</mergeCells><dataValidations count="${dvs.length}">${dvs.map(d=>dv(...d)).join('')}</dataValidations><printOptions horizontalCentered="1"/><pageMargins left="0.25" right="0.25" top="0.35" bottom="0.35" header="0" footer="0"/><pageSetup paperSize="9" scale="${printScale(w.map(([a,b,x])=>x*(b-a+1)))}" orientation="portrait"/></worksheet>`;
}
const listSheet=(cols,widths,head,body,rowHt)=>{
  const n=Math.max(...cols.map(a=>a.length));let rows='';
  for(let r=0;r<n;r++)rows+=`<row r="${r+1}" ht="${rowHt}" customHeight="1">`+cols.map((a,i)=>a[r]==null?'':cellS(colName(i+1)+(r+1),r?body:head[i],a[r])).join('')+'</row>';
  return HEAD+`<worksheet ${NS}><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>${widths.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${rows}</sheetData><pageMargins left="0.25" right="0.25" top="0.35" bottom="0.35" header="0" footer="0"/><pageSetup paperSize="9" scale="${printScale(widths)}" orientation="portrait"/></worksheet>`;
};

// grades: [{name,students,items(含 fill)}]，units: 每個年級的「現今單元」下拉清單
const needsWork=x=>x.ng>0||x.marks.some(m=>/△/.test(m));   // 有人答錯或部分答對
async function buildPlan({title,grades,units,diffs,strategies,resources,notes=[],focus=false,note=false,optSheet='B5大小'}){
  const sheets=[],multi=grades.length>1;
  const uCols=grades.map((g,i)=>[(focus?'教學重點':'現今單元')+(multi?`（${g.name}）`:''),...(units[i]||[])]);
  const diffCol=colName(uCols.length+1),diffRange=`選單!$${diffCol}$2:$${diffCol}$${diffs.length+1}`,noteCol=colName(uCols.length+2),noteRange=notes.length?`選單!$${noteCol}$2:$${noteCol}$${notes.length+1}`:'';
  grades.forEach((g,i)=>{
    const col=colName(i+1),unitRange=units[i]?.length?`選單!$${col}$2:$${col}$${units[i].length+1}`:'',sfx=multi?'_'+g.name:'';
    const base={title,stratN:strategies.length,resN:resources.length,students:g.students,unitRange,diffRange,noteRange,focus,note,optSheet};
    sheets.push({name:('刪除全對的能力指標'+sfx).slice(0,31),plan:1,xml:planSheet({...base,items:g.items.filter(needsWork),selected:i===0})});
    sheets.push({name:('課程規畫表無刪除'+sfx).slice(0,31),plan:1,xml:planSheet({...base,items:g.items})});
  });
  sheets.push({name:optSheet,xml:listSheet([['教學策略:',...strategies],['教材、資源或使用平台:',...resources]],note?[62,46]:[37.3,39.1],[18,19],20,39.75)});
  sheets.push({name:'選單',xml:listSheet([...uCols,['學習困難說明',...diffs],...(notes.length?[['教材使用補充說明',...notes]]:[])],[...uCols.map(()=>40),60,40],[...uCols.map(()=>18),19,18],20,22)});
  // 文字集中存在 sharedStrings.xml，和 Excel 自己存檔的方式相同
  const sst=new Map();let uses=0;
  for(const s of sheets)s.xml=s.xml.replace(/t="inlineStr"><is>(<t.*?<\/t>)<\/is>/gs,(_,t)=>{uses++;if(!sst.has(t))sst.set(t,sst.size);return`t="s"><v>${sst.get(t)}</v>`});
  const z=new JSZip(),T='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const ct='application/vnd.openxmlformats-officedocument.spreadsheetml.';
  z.file('[Content_Types].xml',HEAD+`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}sheet.main+xml"/>${sheets.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="${ct}worksheet+xml"/>`).join('')}<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="${ct}sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}styles+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`);
  z.file('_rels/.rels',HEAD+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${T}officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="${T}extended-properties" Target="docProps/app.xml"/></Relationships>`);
  z.file('docProps/app.xml',HEAD+'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>');
  z.file('docProps/core.xml',HEAD+`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>${xesc(title)}</dc:title></cp:coreProperties>`);
  // bookViews 不可省略：各工作表的 workbookViewId 指向它，缺少時 Excel 開檔正常、列印會當機
  z.file('xl/workbook.xml',HEAD+`<workbook ${NS}><workbookPr/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="12060" activeTab="0"/></bookViews><sheets>${sheets.map((s,i)=>`<sheet name="${xesc(s.name)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets><definedNames>${sheets.map((s,i)=>s.plan?`<definedName name="_xlnm.Print_Area" localSheetId="${i}">'${xesc(s.name.replace(/'/g,"''"))}'!${s.xml.match(/<dimension ref="([^"]+)"/)[1].replace(/([A-Z]+)(\d+)/g,'$$$1$$$2')}</definedName>`:'').join('')}${sheets.map((s,i)=>s.plan?`<definedName name="_xlnm.Print_Titles" localSheetId="${i}">'${xesc(s.name.replace(/'/g,"''"))}'!$1:$2</definedName>`:'').join('')}</definedNames><calcPr calcId="191029"/></workbook>`);
  z.file('xl/_rels/workbook.xml.rels',HEAD+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_,i)=>`<Relationship Id="rId${i+1}" Type="${T}worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rIdStr" Type="${T}sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rIdS" Type="${T}styles" Target="styles.xml"/><Relationship Id="rIdT" Type="${T}theme" Target="theme/theme1.xml"/></Relationships>`);
  sheets.forEach((s,i)=>z.file(`xl/worksheets/sheet${i+1}.xml`,s.xml));
  z.file('xl/sharedStrings.xml',HEAD+`<sst ${NS.split(' ')[0]} count="${uses}" uniqueCount="${sst.size}">${[...sst.keys()].map(t=>`<si>${t}</si>`).join('')}</sst>`);
  z.file('xl/styles.xml',TPL_STYLES);z.file('xl/theme/theme1.xml',TPL_THEME);
  for(const k of Object.keys(z.files))if(z.files[k].dir)delete z.files[k];   // Excel 的檔案不含資料夾項目
  return z.generateAsync({type:'blob',compression:'DEFLATE',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
