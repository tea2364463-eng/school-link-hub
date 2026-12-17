/**
 * 学校リンクハブ：閲覧専用Webアプリ。
 * 登録・並べ替えは管理用スプレッドシートで行う。
 */
const HUB_BOOK_PROPERTY_ = 'SCHOOL_LINK_HUB_SPREADSHEET_ID';
const HUB_MAX_ROWS_ = 3000;
const HUB_SCHEMAS_ = [
  {key:'folders', name:'フォルダ', headers:['フォルダID','フォルダ名','親フォルダID','表示順','表示'], sample:[
    ['lessons','授業','',10,true],['science','中２理科','lessons',10,true],['weather','気象','science',10,true],
    ['school','校務','',20,true],['curriculum','教務','school',10,true]
  ]},
  {key:'links', name:'リンク', headers:['リンクID','表示名','URL','フォルダID','説明','タグ・別名','固定ピン','表示順','表示'], sample:[
    ['sample-slide','【見本】前線スライド','https://example.org/','weather','ここを実際の教材URLに差し替えます。','前線, 気象, 投影',true,10,true],
    ['sample-study','【見本】天気図パズル','https://example.org/','weather','ここをパズルのURLに差し替えます。','前線, 気象, Chromebook',false,20,true],
    ['sample-staff','【見本】職朝掲示板','https://example.org/','curriculum','ここを校務用のURLに差し替えます。','掲示板, 校務, 教員用',true,10,true]
  ]},
  {key:'sets', name:'リンクセット', headers:['セットID','セット名','説明','表示順','表示'], sample:[
    ['weather-class','【見本】気象の授業','投影→生徒の活動の順に、使うリンクを開きます。',10,true]
  ]},
  {key:'items', name:'セット内リンク', headers:['セットID','リンクID','表示順','補足'], sample:[
    ['weather-class','sample-slide',10,'導入で投影'],['weather-class','sample-study',20,'生徒の演習']
  ]}
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('学校リンクハブ')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}

/** 管理用シートの「拡張機能 → Apps Script」から、最初に一度実行。 */
function setupSchoolLinkHub() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if(!book)throw new Error('管理用スプレッドシートから「拡張機能 → Apps Script」を開いて実行してください。');
  const lock=LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props=PropertiesService.getScriptProperties();
    const current=props.getProperty(HUB_BOOK_PROPERTY_);
    if(current&&current!==book.getId())throw new Error('すでに別の管理用シートが設定されています。誤接続防止のため変更していません。');
    // 入力済みのシートがある場合は、全シートを先に検査してから新規作成へ進む。
    const present=HUB_SCHEMAS_.map(def=>book.getSheetByName(def.name));
    present.forEach((sheet,i)=>{
      if(sheet&&sheet.getLastRow()>0)hubCheckHeaders_(sheet,HUB_SCHEMAS_[i]);
    });
    const brandNew=HUB_SCHEMAS_.every((def,i)=>!present[i]||present[i].getLastRow()===0);
    HUB_SCHEMAS_.forEach((def,i)=>{
      let sheet=present[i];
      if(!sheet)sheet=book.insertSheet(def.name);
      if(sheet.getLastRow()>0)return;
      const rows=brandNew?[def.headers,...def.sample]:[def.headers];
      sheet.getRange(1,1,rows.length,def.headers.length).setValues(rows);
      sheet.setFrozenRows(1);
      sheet.getRange(1,1,1,def.headers.length).setFontWeight('bold').setBackground('#e5eef7').setFontColor('#173950');
      sheet.setColumnWidths(1,def.headers.length,130);
      if(def.key==='links'){sheet.setColumnWidth(2,210);sheet.setColumnWidth(3,330);sheet.setColumnWidth(5,220);}
    });
    SpreadsheetApp.flush();
    props.setProperty(HUB_BOOK_PROPERTY_,book.getId());
    console.info('学校リンクハブの初期設定が完了しました。既存シートの入力内容は変更していません。');
  } finally {lock.releaseLock();}
}

function hubCheckHeaders_(sheet,def) {
  const expected=def.headers, observed=sheet.getRange(1,1,1,expected.length).getDisplayValues()[0];
  if(!expected.every((title,i)=>String(observed[i]||'').trim()===title)){
    throw new Error('「'+def.name+'」の１行目をREADMEに記載の見出しと順番に合わせてください。');
  }
}

function getSchoolLinkHub() {
  const id=PropertiesService.getScriptProperties().getProperty(HUB_BOOK_PROPERTY_);
  if(!id)return {ok:false,error:'管理用スプレッドシートから setupSchoolLinkHub を実行してください。'};
  try {
    const book=SpreadsheetApp.openById(id), table={};
    HUB_SCHEMAS_.forEach(def=>{
      const sheet=book.getSheetByName(def.name);
      if(!sheet)throw new Error('「'+def.name+'」タブが見つかりません。setupSchoolLinkHub を実行してください。');
      const last=sheet.getLastRow();
      if(last>HUB_MAX_ROWS_+1)throw new Error('「'+def.name+'」の入力行が '+HUB_MAX_ROWS_+' 行を超えています。');
      const rows=sheet.getRange(1,1,Math.max(1,last),def.headers.length).getDisplayValues();
      if(!def.headers.every((title,i)=>String(rows[0][i]||'').trim()===title)){
        throw new Error('「'+def.name+'」の見出しがREADMEと一致していません。');
      }
      table[def.key]=rows.slice(1);
    });
    return {ok:true,...hubNormalize_(table)};
  } catch (error) {
    // 内部のアクセス情報はWeb画面へ返さない。
    const m=String(error?.message||'');
    const safe=/^「(?:フォルダ|リンク|リンクセット|セット内リンク)」(?:タブが|の入力行が|の見出しが)/.test(m);
    return {ok:false,error:safe?m:'リンク一覧を取得できませんでした。管理用シートのアクセス権を確認してください。'};
  }
}

function hubNormalize_(table) {
  const messages=[];
  const note=(tab,i,message)=>messages.push(tab+' '+(i+2)+'行目：'+message);
  const val=(x)=>String(x==null?'':x).trim();
  const yes=x=>['true','on','1','はい','yes','✓'].includes(val(x).toLowerCase());
  const active=x=>!val(x)||yes(x);
  const idOk=x=>/^[A-Za-z0-9_-]{1,64}$/.test(x);
  const urlOk=x=>x.length<=1800&&/^https:\/\/(?:[a-z0-9-]+\.)+[a-z0-9-]+(?::[0-9]{1,5})?(?=[/?#]|$)[^\s\\\x00-\x1f\x7f]*$/i.test(x);
  const order=(x,i)=>(val(x)&&Number.isFinite(Number(x)))?Number(x):10000+i;
  const sorter=(a,b)=>a.order-b.order||a.row-b.row;
  const nonempty=row=>row.some(x=>val(x));
  const rawFolders=new Map(), links=new Map(), rawSets=new Map();

  (table.folders||[]).forEach((row,i)=>{
    if(!nonempty(row))return;
    const [id,title,parent]=row.map(val);
    if(!idOk(id)||!title){note('フォルダ',i,'IDと名前を確認してください。');return;}
    if(rawFolders.has(id)){note('フォルダ',i,'フォルダIDが重複しています。');return;}
    rawFolders.set(id,{id,title,parent,order:order(row[3],i),row:i,enabled:active(row[4])});
  });
  // 未登録の親・循環はルートへ移して修正箇所を示す。一方、非表示の親の子孫はすべて非表示。
  for(const folder of rawFolders.values()){
    if(folder.parent&&!rawFolders.has(folder.parent)){
      note('フォルダ',folder.row,'親フォルダが見つからないため最上位に表示します。');
      folder.parent='';
    }
    const path=new Set([folder.id]); let cursor=folder;
    while(cursor.parent&&rawFolders.has(cursor.parent)){
      if(path.has(cursor.parent)){
        note('フォルダ',cursor.row,'親フォルダが循環しているため最上位に表示します。');
        cursor.parent='';break;
      }
      path.add(cursor.parent);cursor=rawFolders.get(cursor.parent);
    }
  }
  const visibleFolder=id=>{
    while(id){
      const f=rawFolders.get(id);
      if(!f||!f.enabled)return false;
      id=f.parent;
    }
    return true;
  };
  const folders=[...rawFolders.values()].filter(f=>visibleFolder(f.id)).sort(sorter)
    .map(({id,title,parent})=>({id,title,parent}));

  (table.links||[]).forEach((row,i)=>{
    if(!nonempty(row)||!active(row[8]))return;
    const [id,title,url,folder,description,rawTags]=row.map(val);
    if(!idOk(id)||!title||!urlOk(url)){note('リンク',i,'ID、表示名、https:// で始まるURLを確認してください。');return;}
    if(links.has(id)){note('リンク',i,'リンクIDが重複しています。');return;}
    if(folder&&!rawFolders.has(folder)){note('リンク',i,'フォルダIDが未登録のため「未分類」に表示します。');}
    if(folder&&rawFolders.has(folder)&&!visibleFolder(folder))return;
    const tags=[...new Set((rawTags||'').split(/[,、，\n]/).map(val).filter(Boolean))].slice(0,20);
    links.set(id,{id,title,url,folder:rawFolders.has(folder)?folder:'',description,tags,pinned:yes(row[6]),order:order(row[7],i),row:i});
  });
  (table.sets||[]).forEach((row,i)=>{
    if(!nonempty(row)||!active(row[4]))return;
    const [id,title,description]=row.map(val);
    if(!idOk(id)||!title){note('リンクセット',i,'セットIDとセット名を確認してください。');return;}
    if(rawSets.has(id)){note('リンクセット',i,'セットIDが重複しています。');return;}
    rawSets.set(id,{id,title,description,entries:[],used:new Set(),order:order(row[3],i),row:i});
  });
  (table.items||[]).forEach((row,i)=>{
    if(!nonempty(row))return;
    const [setId,linkId]=row.map(val), set=rawSets.get(setId);
    if(!set||!links.has(linkId)){
      // 非表示・未登録リンクの詳細は公開画面へ渡しません。
      note('セット内リンク',i,'セットまたはリンクが未登録・非表示のため、この行は表示されません。');return;
    }
    if(set.used.has(linkId)){note('セット内リンク',i,'同じセットのリンクが重複しています。');return;}
    set.used.add(linkId);
    set.entries.push({linkId,note:val(row[3]),order:order(row[2],i),row:i});
  });
  const sets=[...rawSets.values()].sort(sorter).map(({id,title,description,entries})=>({id,title,description,
    entries:entries.sort(sorter).map(({linkId,note})=>({linkId,note}))}));
  return {folders,links:[...links.values()].sort(sorter).map(({order,row,...link})=>link),sets,
    warnings:messages.slice(0,8),warningCount:messages.length};
}
