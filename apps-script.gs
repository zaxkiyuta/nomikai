// 飲み会 出欠あつめ＆会費同期 用スクリプト（このまま貼り付けてデプロイ）
//
// 使い方:
//  1. https://script.google.com で新しいプロジェクトを作成
//  2. このコードを全部貼り付け
//  3. デプロイ → 新しいデプロイ → 種類「ウェブアプリ」
//  4. 「アクセスできるユーザー」を 全員 にしてデプロイ
//  5. 表示された /exec で終わるURLを、アプリの「集計サーバー」欄へ貼り付け
//
// 出欠データはあなたのGoogleドライブに自動作成される
// スプレッドシート「飲み会 出欠データ」に保存されます。
// 会費・履歴の端末間同期データは、同じスプレッドシート内の
// 「STATE_あいことば」シートに保存されます。

function doPost(e){
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try{
    var b = JSON.parse(e.postData.contents);
    if(b.action==='saveState'){
      var st = stateSheet_(b.key);
      st.getRange(1,1,1,2).setValues([[JSON.stringify(b.payload||{}), new Date()]]);
      return json_({ok:true});
    }
    var sh = sheetFor_(b.eventId);
    var data = sh.getDataRange().getValues();
    var row = -1;
    for(var i=1;i<data.length;i++){ if(String(data[i][0])===String(b.name)){ row=i+1; break; } }
    var rec = [b.name, JSON.stringify(b.marks||{}), b.comment||'', new Date()];
    if(row>0) sh.getRange(row,1,1,4).setValues([rec]);
    else sh.appendRow(rec);
    return json_({ok:true});
  } finally { lock.releaseLock(); }
}

function doGet(e){
  if(e.parameter.syncKey){
    var st = book_().getSheetByName('STATE_'+safeKey_(e.parameter.syncKey));
    var payload = null, updatedAt = null;
    if(st){
      var v = st.getRange(1,1).getValue();
      if(v){ try{ payload = JSON.parse(v); }catch(_){} }
      updatedAt = st.getRange(1,2).getValue();
    }
    return json_({ok:true, payload:payload, updatedAt:updatedAt});
  }
  var id = e.parameter.eventId;
  var out = [];
  var ss = book_();
  var sh = ss.getSheetByName(id);
  if(sh){
    var d = sh.getDataRange().getValues();
    for(var i=1;i<d.length;i++){
      var marks = {}; try{ marks = JSON.parse(d[i][1]); }catch(_){}
      out.push({ name:d[i][0], marks:marks, comment:d[i][2] });
    }
  }
  return json_({ok:true, responses:out});
}

function book_(){
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty('BOOK');
  if(id){ try{ return SpreadsheetApp.openById(id); }catch(_){} }
  var ss = SpreadsheetApp.create('飲み会 出欠データ');
  p.setProperty('BOOK', ss.getId());
  return ss;
}

function sheetFor_(id){
  var ss = book_();
  var sh = ss.getSheetByName(id);
  if(!sh){ sh = ss.insertSheet(id); sh.appendRow(['name','marks','comment','updatedAt']); }
  return sh;
}

function safeKey_(k){ return String(k).replace(/[^0-9A-Za-z_\-]/g,'_').slice(0,80); }

function stateSheet_(key){
  var ss = book_();
  var n = 'STATE_'+safeKey_(key);
  var sh = ss.getSheetByName(n);
  if(!sh){ sh = ss.insertSheet(n); }
  return sh;
}

function json_(o){
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
