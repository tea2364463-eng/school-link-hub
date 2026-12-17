const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const path=require('node:path');
const code=fs.readFileSync(path.join(__dirname,'..','Code.gs'),'utf8');

function harness(){
  const sheets=new Map(), props=new Map();
  const stats={writes:0,flush:0,opens:0};
  function makeSheet(name,rows=[]){
    const sheet={
      rows,
      getLastRow:()=>rows.length,
      getRange(r,c,n,w){
        const range={
          setValues(v){stats.writes++;v.forEach((raw,i)=>{const out=rows[r-1+i]||[];raw.forEach((x,j)=>out[c-1+j]=x);rows[r-1+i]=out;});return range;},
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
    console:{info(){}}
  });
  vm.runInContext(code,globals);
  const plain=x=>JSON.parse(JSON.stringify(x));
  return {g:globals,props,sheets,makeSheet,stats,plain};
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
