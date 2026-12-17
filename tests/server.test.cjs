const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const crypto=require('node:crypto');
const code=fs.readFileSync(path.join(__dirname,'..','Code.gs'),'utf8');

function harness(){
  const sheets=new Map(), props=new Map();
  const stats={writes:0,flush:0,opens:0};let uuid=0;
  const ident={active:'admin@school.invalid',effective:'admin@school.invalid'};
  function makeSheet(name,rows=[]){
    const sheet={
      rows,
      getLastRow:()=>{for(let i=rows.length-1;i>=0;i--)if(rows[i]?.some(x=>x!==''&&x!=null))return i+1;return 0;},getMaxRows:()=>Math.max(rows.length,1000),
      getRange(r,c,n=1,w=1){
        const range={
          setValues(v){stats.writes++;v.forEach((raw,i)=>{const out=rows[r-1+i]||[];raw.forEach((x,j)=>out[c-1+j]=x);rows[r-1+i]=out;});return range;},
          clearContent(){return range.setValues([Array(w).fill('')]);},
          getValues(){return Array.from({length:n},(_,i)=>Array.from({length:w},(_,j)=>rows[r-1+i]?.[c-1+j]??''));},
          setValue(v){return range.setValues([[v]]);},getFormula(){return String(rows[r-1]?.[c-1]||'').startsWith('=')?rows[r-1][c-1]:'';},
          getFormulas(){return range.getValues().map(row=>row.map(x=>String(x).startsWith('=')?x:''));},
          getDisplayValues(){return Array.from({length:n},(_,i)=>Array.from({length:w},(_,j)=>String(rows[r-1+i]?.[c-1+j]??'')));},
          setFontWeight(){return range;},setBackground(){return range;},setFontColor(){return range;}
        };return range;
      },
      setFrozenRows(){},setColumnWidths(){},setColumnWidth(){}
    };
    sheets.set(name,sheet);return sheet;
  }
  const book={getId:()=> 'id-only-in-test',getSheetByName:n=>sheets.get(n)||null,insertSheet:makeSheet};
  const globals=vm.createContext({
    SpreadsheetApp:{getActiveSpreadsheet:()=>book,flush:()=>stats.flush++,openById:()=>{stats.opens++;return book;}},
    PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)||null,setProperty:(k,v)=>props.set(k,v)})},
    LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
    Session:{getActiveUser:()=>({getEmail:()=>ident.active}),getEffectiveUser:()=>({getEmail:()=>ident.effective})},
    Utilities:{getUuid:()=>String(++uuid).padStart(36,'0'),DigestAlgorithm:{SHA_256:'sha256'},Charset:{UTF_8:'utf8'},computeDigest:(algorithm,value)=>Array.from(crypto.createHash(algorithm).update(value,'utf8').digest())},
    console:{info(){}}
  });
  vm.runInContext(code,globals);
  const plain=x=>JSON.parse(JSON.stringify(x));
  return {g:globals,props,sheets,makeSheet,stats,plain,ident};
}

test('empty state, four tabs, repeated setup preserves contents',()=>{
  const {g,sheets,stats}=harness();
  assert.equal(g.getSchoolLinkHub().ok,false);
  assert.equal(stats.opens,0);
  g.setupSchoolLinkHub();
  assert.deepEqual([...sheets.keys()],['フォルダ','リンク','リンクセット','セット内リンク']);
  const rows=sheets.get('リンク').rows;rows[1][1]='変更した名前';
  g.setupSchoolLinkHub();assert.equal(stats.writes,4);
  const page=g.getSchoolLinkHub();
  assert.equal(page.ok,true);assert.equal(page.links[0].title,'変更した名前');
  assert.equal(page.links.filter(l=>l.pinned).length,2);
  assert.equal(page.sets[0].entries.length,2);
  assert.ok(!JSON.stringify(page).includes('id-only-in-test'));
});
test('bad existing header blocks setup before touching other tabs',()=>{
  const {g,sheets,makeSheet,stats,props}=harness();makeSheet('リンク',[['独自の見出し']]);
  assert.throws(()=>g.setupSchoolLinkHub(),/見出し/);
  assert.equal(stats.writes,0);assert.equal(sheets.size,1);assert.equal(props.size,0);
});
test('an already configured book cannot be silently replaced',()=>{
  const {g,props,stats}=harness();
  props.set('SCHOOL_LINK_HUB_SPREADSHEET_ID','another-spreadsheet');
  assert.throws(()=>g.setupSchoolLinkHub(),/別の管理用/);
  assert.equal(stats.writes,0);
});
test('nested folders, repaired cycles, hidden tree, safe URLs and reused ordered links',()=>{
  const {g,plain}=harness();
  const h='https://example.org/';
  const d=plain(g.hubNormalize_({
    folders:[['a','授業','',10,'TRUE'],['b','中２理科','a',10,'TRUE'],['c','気象','b',10,'TRUE'],
      ['hidden','非表示の親','',20,'FALSE'],['hidden-child','非表示の子','hidden',10,'TRUE'],
      ['x','循環X','y',10,'TRUE'],['y','循環Y','x',20,'TRUE'],['lost','親なし','missing',50,'TRUE']],
    links:[['l1','前線スライド',h,'c','授業','天気、 前線','TRUE',20,'TRUE'],
      ['l2','天気図',h,'c','','気象','FALSE',10,'TRUE'],
      ['secret','非表示リンク',h,'hidden-child','','','TRUE',10,'TRUE'],
      ['off','明示非表示',h,'','','','TRUE',10,'FALSE'],
      ['bad','無効','javascript:alert(1)','','','','TRUE',1,'TRUE'],
      ['bad2','無効','https://example.org@evil.invalid/','','','','TRUE',1,'TRUE'],
      ['root','分類なし',h,'unknown','','',false,1,'TRUE']],
    sets:[['s1','実習','','10','TRUE'],['s2','復習','','20','TRUE']],
    items:[['s1','l1',20,'説明'],['s1','l2',10,'先に開く'],['s2','l1',10,'同じ資料'],
      ['s2','secret',20,'出ない'],['s2','l1',30,'重複']]
  }));
  assert.deepEqual(d.links.map(l=>l.id),['root','l2','l1']);
  assert.deepEqual(d.folders.filter(f=>f.id==='c'||f.id==='b').map(f=>f.parent),['a','b']);
  assert.ok(!d.folders.some(f=>f.id.startsWith('hidden')));
  assert.deepEqual(d.sets.map(s=>s.entries.map(i=>i.linkId)),[['l2','l1'],['l1']]);
  assert.equal(d.links.find(l=>l.id==='root').folder,'');
  assert.deepEqual(d.links.find(l=>l.id==='l1').tags,['天気','前線']);
  assert.ok(d.folders.some(f=>f.id==='lost'&&f.parent===''));
  assert.ok(d.warningCount>=5);
  assert.ok(!JSON.stringify(d).includes('javascript:'));
});

test('only the configured administrator can write, even when the app runs as the owner',()=>{
  const {g,ident,stats}=harness();g.setupSchoolLinkHub();
  const start=g.getSchoolLinkHub();
  assert.equal(start.canEdit,true);
  assert.equal(typeof start.revision,'string');
  assert.ok(!JSON.stringify(start).includes(ident.active));
  ident.active='reader@school.invalid';
  assert.equal(g.getSchoolLinkHub().canEdit,false);
  assert.equal(g.getSchoolLinkHub().revision,null);
  const writes=stats.writes;
  assert.equal(g.moveSchoolHubItem({kind:'link',id:'sample-slide',place:'root',revision:start.revision}).ok,false);
  ident.active='';
  assert.equal(g.moveSchoolHubItem({kind:'link',id:'sample-slide',place:'root',revision:start.revision}).ok,false);
  assert.equal(stats.writes,writes);
});
test('moving a folder preserves its child folders and links; cycles and stale writes are rejected',()=>{
  const {g,sheets,plain}=harness();g.setupSchoolLinkHub();
  const start=g.getSchoolLinkHub();
  const denied=g.moveSchoolHubItem({kind:'folder',id:'lessons',place:'inside',target:'weather',revision:start.revision});
  assert.match(denied.error,/下位フォルダ/);
  const first=g.moveSchoolHubItem({kind:'folder',id:'science',place:'inside',target:'school',revision:start.revision});
  assert.equal(first.ok,true);assert.equal(first.folders.find(x=>x.id==='science').parent,'school');
  assert.equal(first.folders.find(x=>x.id==='weather').parent,'science');
  assert.equal(first.links.find(x=>x.id==='sample-slide').folder,'weather');
  assert.equal(sheets.get('フォルダ').rows[2][2],'school');
  assert.equal(g.moveSchoolHubItem({kind:'link',id:'sample-slide',place:'root',revision:start.revision}).stale,true);
  const root=g.moveSchoolHubItem({kind:'link',id:'sample-slide',place:'root',revision:first.revision});
  assert.equal(root.ok,true);assert.equal(root.links.find(x=>x.id==='sample-slide').folder,'');
  assert.deepEqual(plain(root.sets[0].entries.map(x=>x.linkId)),['sample-slide','sample-study']);
  assert.equal(sheets.get('リンク').rows[1][2],'https://example.org/');
  assert.equal(g.getSchoolLinkHub().revision,root.revision);
});
test('manual row order conflicts are not silently overwritten',()=>{
  const {g,sheets}=harness();g.setupSchoolLinkHub();
  const view=g.getSchoolLinkHub();
  sheets.get('リンク').rows[1][1]='変更されました';
  const result=g.moveSchoolHubItem({kind:'link',id:'sample-study',place:'before',target:'sample-slide',revision:view.revision});
  assert.equal(result.stale,true);
  assert.equal(sheets.get('リンク').rows[1][1],'変更されました');
});
test('reordering among equal sort values preserves list ordering and rejects formula changes',()=>{
  const {g,sheets,plain}=harness();g.setupSchoolLinkHub();
  const rows=sheets.get('リンク').rows;
  rows[2][7]=10;rows.push(['l3','追加','https://example.org','weather','','',false,10,true]);
  const start=g.getSchoolLinkHub();
  const next=g.moveSchoolHubItem({kind:'link',id:'l3',place:'after',target:'sample-slide',revision:start.revision});
  assert.equal(next.ok,true);
  assert.deepEqual(plain(next.links.filter(x=>x.folder==='weather').map(x=>x.id)),['sample-slide','l3','sample-study']);
  rows[2][7]='=SUM(1,2)';
  const view=g.getSchoolLinkHub();
  assert.match(g.moveSchoolHubItem({kind:'link',id:'sample-study',place:'before',target:'sample-slide',revision:view.revision}).error,/数式/);
  assert.equal(rows[2][7],'=SUM(1,2)');
});

function save(g,kind,values={}){
  return g.saveSchoolHubItem({kind,id:'',title:'新規',parent:'',url:'https://example.org/new',description:'',tags:'',enabled:true,pinned:false,
    revision:g.getSchoolLinkHub().revision,...values});
}
test('authorized creation, move through edit, hidden restore, preserve stable IDs and sets',()=>{
  const {g,sheets}=harness();
  g.setupSchoolLinkHub();
  const f=save(g,'folder',{title:'実験',parent:'science'});assert.equal(f.ok,true);assert.ok(f.savedId.startsWith('f-'));
  const l=save(g,'link',{title:'測定',parent:f.savedId,pinned:true});
  assert.equal(l.ok,true);assert.ok(l.links.some(x=>x.id===l.savedId&&x.folder===f.savedId&&x.pinned));
  const edit=save(g,'link',{id:'sample-slide',title:'改題',parent:f.savedId,description:'教材',tags:'前線、投影'});
  assert.equal(edit.ok,true);assert.equal(edit.savedId,'sample-slide');assert.equal(edit.sets[0].entries[0].linkId,'sample-slide');
  const hidden=save(g,'folder',{id:f.savedId,title:'実験',parent:'science',enabled:false});assert.equal(hidden.ok,true);
  assert.ok(!hidden.links.some(x=>x.id===l.savedId));assert.ok(hidden.editor.links.some(x=>x.id===l.savedId&&x.enabled===true&&x.visible===false));
  const restored=save(g,'folder',{id:f.savedId,title:'実験',parent:'science',enabled:true});assert.equal(restored.ok,true);assert.ok(restored.links.some(x=>x.id===l.savedId));
  assert.equal(sheets.get('リンク').rows.length,5);
});
test('viewer does not receive hidden records and cannot send mutations even when server is owner',()=>{
  const {g,ident,stats}=harness();
  g.setupSchoolLinkHub();
  save(g,'link',{title:'非表示教材',enabled:false});
  const admin=g.getSchoolLinkHub();assert.equal(admin.editStatus,'admin');
  const writes=stats.writes;
  ident.active='';
  const anonymous=g.getSchoolLinkHub();assert.equal(anonymous.editStatus,'identity');assert.equal(anonymous.editor,undefined);
  assert.equal(JSON.stringify(anonymous).includes('非表示教材'),false);
  assert.equal(save(g,'link',{revision:admin.revision}).ok,false);assert.equal(stats.writes,writes);
  ident.active='other@school.invalid';
  assert.equal(g.getSchoolLinkHub().editStatus,'viewer');
  assert.equal(save(g,'link',{revision:admin.revision}).ok,false);assert.equal(stats.writes,writes);
});
test('stale write, formula text, unsafe URLs, parent cycle and formula-backed rows are rejected',()=>{
  const {g,sheets,stats}=harness();
  g.setupSchoolLinkHub(); const prev=g.getSchoolLinkHub().revision;
  sheets.get('リンク').rows[1][1]='外部から変更';const writes=stats.writes;
  assert.equal(save(g,'link',{revision:prev}).stale,true);
  for(const values of [{title:' =SUM(1,2)'},{description:'=A1'},{url:'javascript:alert(1)'},{parent:'nope'}])assert.equal(save(g,'link',values).ok,false);
  assert.equal(save(g,'folder',{id:'science',parent:'weather'}).ok,false);
  assert.equal(save(g,'folder',{id:'science',parent:'science'}).ok,false);
  sheets.get('リンク').rows[1][4]='=A1';
  const x=save(g,'link',{id:'sample-slide',parent:'weather'});assert.match(x.error,/数式/);assert.equal(stats.writes,writes);
});

test('admin deletes a link and its set membership without deleting other links or the set',()=>{
  const {g,sheets}=harness();g.setupSchoolLinkHub();
  const prev=g.getSchoolLinkHub();
  const result=g.deleteSchoolHubItem({kind:'link',id:'sample-slide',revision:prev.revision});
  assert.equal(result.ok,true);assert.equal(result.deletedId,'sample-slide');
  assert.equal(result.links.some(l=>l.id==='sample-slide'),false);
  assert.equal(result.sets[0].entries[0].linkId,'sample-study');
  assert.equal(result.sets[0].entries.length,1);assert.equal(sheets.get('リンク').rows[1][0],'');
  assert.equal(g.getSchoolLinkHub().revision,result.revision);
  assert.equal(save(g,'link',{title:'削除後の登録',revision:result.revision}).ok,true);
});
test('nonempty and hidden children protect folders, while an empty folder can be deleted',()=>{
  const {g}=harness();g.setupSchoolLinkHub();
  const e=save(g,'folder',{title:'空き'});
  const child=save(g,'link',{title:'見えないリンク',parent:e.savedId,enabled:false});
  assert.match(g.deleteSchoolHubItem({kind:'folder',id:e.savedId,revision:child.revision}).error,/中に/);
  const removed=g.deleteSchoolHubItem({kind:'link',id:child.savedId,revision:child.revision});
  assert.equal(removed.ok,true);
  const cleaned=g.deleteSchoolHubItem({kind:'folder',id:e.savedId,revision:removed.revision});
  assert.equal(cleaned.ok,true);assert.equal(g.getSchoolLinkHub().revision,cleaned.revision);
});
test('delete rejects viewers, changed set memberships, and formulas before clearing anything',()=>{
  const {g,sheets,ident,stats}=harness();g.setupSchoolLinkHub();
  const req={kind:'link',id:'sample-slide',revision:g.getSchoolLinkHub().revision};
  const before=stats.writes;
  ident.active='';assert.equal(g.deleteSchoolHubItem(req).ok,false);
  ident.active=ident.effective;
  sheets.get('セット内リンク').rows[1][3]='外から更新';
  assert.equal(g.deleteSchoolHubItem(req).stale,true);
  sheets.get('セット内リンク').rows[1][3]='=A1';
  const retry=g.deleteSchoolHubItem({...req,revision:g.getSchoolLinkHub().revision});
  assert.match(retry.error,/数式/);assert.equal(stats.writes,before);
});
