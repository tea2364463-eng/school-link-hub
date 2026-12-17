/**
 * 学校リンクハブ：閲覧と管理者による登録・編集・並べ替え。
 */
const HUB_BOOK_PROPERTY_ = 'SCHOOL_LINK_HUB_SPREADSHEET_ID';
const HUB_MAX_ROWS_ = 3000;
const HUB_ADMIN_PROPERTY_ = 'SCHOOL_LINK_HUB_ADMIN_EMAIL';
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
    const email=hubNormalizeEmail_(Session.getEffectiveUser().getEmail());
    if(email&&!props.getProperty(HUB_ADMIN_PROPERTY_))props.setProperty(HUB_ADMIN_PROPERTY_,email);
    console.info('学校リンクハブの初期設定が完了しました。既存シートの入力内容は変更していません。');
  } finally {lock.releaseLock();}
}

function hubCheckHeaders_(sheet,def) {
  const expected=def.headers, observed=sheet.getRange(1,1,1,expected.length).getDisplayValues()[0];
  if(!expected.every((title,i)=>String(observed[i]||'').trim()===title)){
    throw new Error('「'+def.name+'」の１行目をREADMEに記載の見出しと順番に合わせてください。');
  }
}

function hubNormalizeEmail_(email){return String(email||'').trim().toLowerCase();}
function hubEditStatus_(){
  try {
    const admin=hubNormalizeEmail_(PropertiesService.getScriptProperties().getProperty(HUB_ADMIN_PROPERTY_));
    const user=hubNormalizeEmail_(Session.getActiveUser().getEmail());
    if(!admin)return 'setup';
    if(!user)return 'identity';
    return user===admin?'admin':'viewer';
  }catch(error){return 'identity';}
}
function hubCanEdit_(){return hubEditStatus_()==='admin';}
function hubValidUrl_(x){return x.length<=1800&&/^https:\/\/(?:[a-z0-9-]+\.)+[a-z0-9-]+(?::[0-9]{1,5})?(?=[/?#]|$)[^\s\\\x00-\x1f\x7f]*$/i.test(x);}
function hubYes_(x){return ['true','on','1','はい','yes','✓'].includes(String(x??'').trim().toLowerCase());}
function hubEnabled_(x){return !String(x??'').trim()||hubYes_(x);}

function hubRead_(id){
  const book=SpreadsheetApp.openById(id), table={}, tabs={};
  HUB_SCHEMAS_.forEach(def=>{
    const sheet=book.getSheetByName(def.name);
    if(!sheet)throw new Error('「'+def.name+'」タブが見つかりません。setupSchoolLinkHub を実行してください。');
    const last=sheet.getLastRow();
    if(last>HUB_MAX_ROWS_+1)throw new Error('「'+def.name+'」の入力行が '+HUB_MAX_ROWS_+' 行を超えています。');
    const rows=sheet.getRange(1,1,Math.max(1,last),def.headers.length).getValues();
    if(!def.headers.every((title,i)=>String(rows[0][i]||'').trim()===title)){
      throw new Error('「'+def.name+'」の見出しがREADMEと一致していません。');
    }
    table[def.key]=rows.slice(1);tabs[def.key]=sheet;
  });
  return {table,tabs};
}

function hubRevision_(table){
  const raw=JSON.stringify([table.folders,table.links,table.items]);
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,raw,Utilities.Charset.UTF_8)
    .map(n=>(n&255).toString(16).padStart(2,'0')).join('');
}

function hubResponse_(table,canEdit,editStatus){
  const visible=hubNormalize_(table);
  const response={ok:true,...visible,canEdit,editStatus:editStatus||(canEdit?'admin':'viewer'),revision:canEdit?hubRevision_(table):null};
  if(canEdit){
    const detail=hubNormalize_({
      folders:table.folders.map(row=>row.some(x=>String(x??'').trim())?[...row.slice(0,4),true]:row),
      links:table.links.map(row=>row.some(x=>String(x??'').trim())?[...row.slice(0,8),true]:row),
      sets:[],items:[]
    },true);
    const visibleFolder=new Set(visible.folders.map(x=>x.id)), visibleLink=new Set(visible.links.map(x=>x.id));
    response.editor={
      folders:detail.folders.map(({row,order,...item})=>({...item,enabled:hubEnabled_(table.folders[row][4]),visible:visibleFolder.has(item.id)})),
      links:detail.links.map(({row,order,tags,...item})=>({...item,tags:String(table.links[row][5]??''),enabled:hubEnabled_(table.links[row][8]),visible:visibleLink.has(item.id)}))
    };
  }
  return response;
}

function getSchoolLinkHub() {
  const id=PropertiesService.getScriptProperties().getProperty(HUB_BOOK_PROPERTY_);
  if(!id)return {ok:false,error:'管理用スプレッドシートから setupSchoolLinkHub を実行してください。'};
  try {const status=hubEditStatus_();return hubResponse_(hubRead_(id).table,status==='admin',status);}
  catch (error) {
    const m=String(error?.message||'');
    const safe=/^「(?:フォルダ|リンク|リンクセット|セット内リンク)」(?:タブが|の入力行が|の見出しが)/.test(m);
    return {ok:false,error:safe?m:'リンク一覧を取得できませんでした。管理用シートのアクセス権を確認してください。'};
  }
}

function hubMovePlan_(snapshot,move){
  if(!move||!['folder','link'].includes(move.kind)||!['root','inside','before','after'].includes(move.place))return {error:'移動先を指定してください。'};
  const isFolder=move.kind==='folder', key=isFolder?'folders':'links', parents=isFolder?'parent':'folder';
  const list=snapshot[key], source=list.find(x=>x.id===move.id);
  if(!source)return {error:'移動する項目が見つかりません。'};
  const folders=new Map(snapshot.folders.map(x=>[x.id,x]));
  const target=(move.place==='before'||move.place==='after')?list.find(x=>x.id===move.target):null;
  if((move.place==='before'||move.place==='after')&&!target)return {error:'移動先は同じ種類の行を選んでください。'};
  if(target?.id===source.id)return {key,patches:[]};
  if(move.place==='inside'&&!folders.has(move.target))return {error:'移動先のフォルダが見つかりません。'};
  const parent=move.place==='root'?'':move.place==='inside'?move.target:target[parents];
  if(isFolder){
    let walk=parent;
    while(walk){
      if(walk===source.id)return {error:'フォルダを自分自身や、その下位フォルダへ移すことはできません。'};
      walk=folders.get(walk)?.parent||'';
    }
  }
  const existing=list.filter(x=>x[parents]===parent), peers=existing.filter(x=>x.id!==source.id);
  const index=target?peers.findIndex(x=>x.id===target.id)+(move.place==='after'?1:0):peers.length;
  if(source[parents]===parent&&existing[index]?.id===source.id)return {key,patches:[]};
  const left=peers[index-1]?.order, right=peers[index]?.order;
  const middle=left!=null&&right!=null?left/2+right/2:left!=null?left+10:right!=null?right-10:10;
  const parentCol=isFolder?2:3, orderCol=isFolder?3:7;
  const patches=[];
  if(source[parents]!==parent)patches.push({row:source.row,col:parentCol,value:parent});
  if(Number.isFinite(middle)&&(left==null||middle>left)&&(right==null||middle<right)){
    patches.push({row:source.row,col:orderCol,value:middle});
  }else{
    if(peers.length>120)return {error:'このフォルダでは表示順の調整が必要です。シートで表示順に間隔を空けてから再試行してください。'};
    peers.splice(index,0,source);
    peers.forEach((item,i)=>patches.push({row:item.row,col:orderCol,value:(i+1)*10}));
  }
  return {key,patches};
}

function moveSchoolHubItem(move){
  // run-as-owner のWebアプリでも、ブラウザの編集ボタンだけを信用しない。
  if(!hubCanEdit_())return {ok:false,error:'並べ替えは、初期設定を実行したアカウントで、ログインを確認できるときだけ使えます。'};
  if(!move||typeof move.id!=='string'||typeof move.revision!=='string')return {ok:false,error:'移動する項目を指定してください。'};
  const id=PropertiesService.getScriptProperties().getProperty(HUB_BOOK_PROPERTY_);
  if(!id)return {ok:false,error:'初期設定が必要です。'};
  const lock=LockService.getScriptLock();
  let locked=false;
  try{
    lock.waitLock(15000);locked=true;
    const {table,tabs}=hubRead_(id);
    if(hubRevision_(table)!==move.revision)return {ok:false,stale:true,error:'シートが別の場所で更新されました。一覧を更新してから再試行してください。'};
    const plan=hubMovePlan_(hubNormalize_(table,true),move);
    if(plan.error)return {ok:false,error:plan.error};
    const cells=plan.patches.map(p=>{
      const range=tabs[plan.key].getRange(p.row+2,p.col+1);
      return {range,...p,valueBefore:table[plan.key][p.row][p.col]};
    });
    if(cells.some(p=>p.range.getFormula()))return {ok:false,error:'移動先の「フォルダID」または「表示順」に数式があります。シート側で調整してください。'};
    const applied=[];
    try{
      cells.forEach(p=>{applied.push(p);p.range.setValue(p.value);});
      if(cells.length)SpreadsheetApp.flush();
    }catch(error){
      try{applied.reverse().forEach(p=>p.range.setValue(p.valueBefore));SpreadsheetApp.flush();}
      catch(rollback){return {ok:false,stale:true,error:'並べ替えを完了できませんでした。一覧を更新し、シートの設定を確認してください。'};}
      return {ok:false,error:'並べ替えに失敗しました。変更前の状態に戻しました。'};
    }
    cells.forEach(p=>{table[plan.key][p.row][p.col]=p.value;});
    return hubResponse_(table,true);
  }catch(error){return {ok:false,error:'並べ替えを保存できませんでした。少し待ってから再試行してください。'};}
  finally{if(locked)lock.releaseLock();}
}


/** ブラウザからの登録・編集。IDは固定し、非表示でも登録行は残す。 */
function saveSchoolHubItem(change){
  if(!hubCanEdit_())return {ok:false,error:'登録・編集は、初期設定を実行した管理者だけが使えます。'};
  if(!change||!['folder','link'].includes(change.kind)||typeof change.revision!=='string'||typeof change.id!=='string')
    return {ok:false,error:'編集する項目が不明です。'};
  const folder=change.kind==='folder';
  const val=(x,max)=>typeof x==='string'&&x.trim().length<=max&&!/^\s*=/.test(x)?x.trim():null;
  const title=val(change.title,160), parent=val(change.parent,64), url=folder?'':val(change.url,1800);
  const desc=folder?'':val(change.description,600), tags=folder?'':val(change.tags,400);
  const idOK=x=>/^[A-Za-z0-9_-]{1,64}$/.test(x);
  if(!title||parent===null||(parent&&!idOK(parent))||desc===null||tags===null||
    typeof change.enabled!=='boolean'||(!folder&&typeof change.pinned!=='boolean')||(change.id&&!idOK(change.id)))
    return {ok:false,error:'名前・入力欄を確認してください。数式として始まる入力は使えません。'};
  if(!folder&&(!url||!hubValidUrl_(url)))return {ok:false,error:'https:// から始まるリンク先を入力してください。'};
  const bookId=PropertiesService.getScriptProperties().getProperty(HUB_BOOK_PROPERTY_);
  if(!bookId)return {ok:false,error:'初期設定が必要です。'};
  const lock=LockService.getScriptLock();let locked=false;
  try{
    lock.waitLock(15000);locked=true;
    const {table,tabs}=hubRead_(bookId);
    if(hubRevision_(table)!==change.revision)return {ok:false,stale:true,error:'別の場所で更新されました。入力内容を残したまま「最新を取得」して確認してください。'};
    const key=folder?'folders':'links', rows=table[key], sheet=tabs[key], creating=!change.id;
    const keyOf=x=>String(x??'').trim();
    const matches=rows.map((row,i)=>keyOf(row[0])===change.id?i:-1).filter(i=>i>=0);
    if(!creating&&matches.length!==1)return {ok:false,error:'項目が見つからないか、IDが重複しています。シートを確認してください。'};
    if(creating&&rows.length>=HUB_MAX_ROWS_)return {ok:false,error:'登録上限に達しました。管理用シートを確認してください。'};
    const index=creating?rows.length:matches[0], prior=creating?null:rows[index];
    const id=creating?(folder?'f-':'l-')+Utilities.getUuid():change.id;
    if(creating&&rows.some(row=>keyOf(row[0])===id))return {ok:false,error:'IDを作成できませんでした。もう一度お試しください。'};
    const parents=new Map(), seenDuplicate=new Set();
    table.folders.forEach(row=>{
      const k=keyOf(row[0]);if(!idOK(k)||!keyOf(row[1]))return;
      if(parents.has(k))seenDuplicate.add(k);
      parents.set(k,keyOf(row[2]));
    });
    const seen=new Set(folder?[id]:[]);
    for(let step=parent;step;step=parents.get(step)){
      if(!parents.has(step)||seenDuplicate.has(step))return {ok:false,error:'移動先のフォルダが見つからないか重複しています。'};
      if(seen.has(step))return {ok:false,error:'フォルダを自分自身やその下位フォルダに入れることはできません。'};
      seen.add(step);
    }
    const parentCol=folder?2:3,orderCol=folder?3:7;
    let rank=prior?.[orderCol];
    if(creating||keyOf(prior[parentCol])!==parent){
      let last=0;
      rows.forEach((row,i)=>{
        if(!keyOf(row[0])||keyOf(row[parentCol])!==parent)return;
        const raw=keyOf(row[orderCol]);
        last=Math.max(last,raw&&Number.isFinite(Number(raw))?Number(raw):10000+i);
      });
      rank=last+10;
      if(!Number.isFinite(rank)||rank<=last)return {ok:false,error:'表示順をシートで調整してからもう一度お試しください。'};
    }
    const update=folder?[id,title,parent,rank,change.enabled]:[id,title,url,parent,desc,tags,change.pinned,rank,change.enabled];
    let range;
    if(creating){
      if(sheet.getMaxRows()<index+2)sheet.insertRowsAfter(sheet.getMaxRows(),index+2-sheet.getMaxRows());
      range=sheet.getRange(index+2,1,1,update.length);
    }else{
      range=sheet.getRange(index+2,2,1,update.length-1);
      if(range.getFormulas()[0].some(Boolean))return {ok:false,error:'この行には数式があり、アプリからは上書きできません。シートで編集してください。'};
    }
    try{range.setValues([creating?update:update.slice(1)]);SpreadsheetApp.flush();}
    catch(error){
      try{range.setValues([creating?update.map(()=>''):prior.slice(1)]);SpreadsheetApp.flush();}
      catch(rollback){return {ok:false,stale:true,error:'保存状態を確認できませんでした。「最新を取得」で確認してください。'};}
      return {ok:false,error:'保存できなかったため、変更前の状態に戻しました。'};
    }
    rows[index]=update;
    return {...hubResponse_(table,true),savedId:id};
  }catch(error){return {ok:false,error:'保存できませんでした。少し待ってから再試行してください。'};}
  finally{if(locked)lock.releaseLock();}
}


/** 項目の管理列だけ消す。フォルダの連鎖削除とリンク先ファイルの削除はしない。 */
function deleteSchoolHubItem(change){
  if(!hubCanEdit_())return {ok:false,error:'削除は、初期設定を実行した管理者だけが使えます。'};
  if(!change||!['folder','link'].includes(change.kind)||typeof change.id!=='string'||
     !/^[A-Za-z0-9_-]{1,64}$/.test(change.id)||typeof change.revision!=='string')
    return {ok:false,error:'削除する項目を指定してください。'};
  const bookId=PropertiesService.getScriptProperties().getProperty(HUB_BOOK_PROPERTY_);
  if(!bookId)return {ok:false,error:'初期設定が必要です。'};
  const lock=LockService.getScriptLock();let locked=false;
  try{
    lock.waitLock(15000);locked=true;
    const {table,tabs}=hubRead_(bookId);
    if(hubRevision_(table)!==change.revision)return {ok:false,stale:true,error:'一覧が更新されました。「最新を取得」してから、削除する項目を確認してください。'};
    const folder=change.kind==='folder',key=folder?'folders':'links',rows=table[key],id=change.id;
    const val=x=>String(x??'').trim();
    const matches=rows.map((row,i)=>val(row[0])===id?i:-1).filter(i=>i>=0);
    if(matches.length!==1)return {ok:false,error:'項目が見つからないか、IDが重複しています。シートを確認してください。'};
    if(folder&&(table.folders.some(row=>val(row[2])===id)||table.links.some(row=>val(row[3])===id)))
      return {ok:false,error:'中にフォルダまたはリンクがあります。非表示のものも含め、別の場所に移動してから削除してください。'};
    const index=matches[0];
    const removal=(k,i)=>{
      const values=table[k][i];
      return {range:tabs[k].getRange(i+2,1,1,values.length),values};
    };
    const cells=[removal(key,index)];
    if(!folder)table.items.forEach((row,i)=>{if(val(row[1])===id)cells.push(removal('items',i));});
    if(cells.some(x=>x.range.getFormulas()[0].some(Boolean)))
      return {ok:false,error:'削除対象に数式があるため、アプリからは削除していません。管理用シートで確認してください。'};
    const applied=[];
    try{
      cells.forEach(x=>{applied.push(x);x.range.clearContent();});
      SpreadsheetApp.flush();
    }catch(error){
      try{applied.reverse().forEach(x=>x.range.setValues([x.values]));SpreadsheetApp.flush();}
      catch(rollback){return {ok:false,stale:true,error:'削除結果を確認できませんでした。「最新を取得」し、管理用シートも確認してください。'};}
      return {ok:false,error:'削除できなかったため、変更前の状態に戻しました。'};
    }
    try{return {...hubResponse_(hubRead_(bookId).table,true),deletedId:id};}
    catch(error){return {ok:false,stale:true,error:'削除後の一覧を取得できませんでした。「最新を取得」で確認してください。'};}
  }catch(error){return {ok:false,error:'削除できませんでした。少し待ってから再試行してください。'};}
  finally{if(locked)lock.releaseLock();}
}

function hubNormalize_(table,detailed=false) {
  const messages=[];
  const note=(tab,i,message)=>messages.push(tab+' '+(i+2)+'行目：'+message);
  const val=(x)=>String(x==null?'':x).trim();
  const yes=hubYes_,active=hubEnabled_;
  const idOk=x=>/^[A-Za-z0-9_-]{1,64}$/.test(x);
  const urlOk=hubValidUrl_;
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
    .map(({id,title,parent,order,row})=>detailed?{id,title,parent,order,row}:{id,title,parent});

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
  return {folders,links:[...links.values()].sort(sorter).map(({order,row,...link})=>detailed?{...link,order,row}:link),sets,
    warnings:messages.slice(0,8),warningCount:messages.length};
}
