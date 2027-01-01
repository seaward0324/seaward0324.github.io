/* 用 macOS 內建的 JavaScriptCore 執行真正的 Code.gs，Google 的服務用假的代替 */
ObjC.import('Foundation');
function readFile(p){ var s=$.NSString.stringWithContentsOfFileEncodingError(p,$.NSUTF8StringEncoding,null); return s.isNil()? null : ObjC.unwrap(s); }
function writeFile(p,t){ $(t).writeToFileAtomicallyEncodingError(p,true,$.NSUTF8StringEncoding,null); }
function run(argv){
  var code=readFile(argv[0]), dbPath=argv[1], req=readFile(argv[2]);
  var db=JSON.parse(readFile(dbPath)||'{"sheets":{},"props":{},"cache":{}}');
  var con={log:function(){db.log=(db.log||[]).concat([[].join.call(arguments,' ')]).slice(-20);}}; con.error=con.log;
  function Sheet(n){ this.n=n; this.d=db.sheets[n]; }
  Sheet.prototype={
    getLastRow:function(){ var r=this.d.rows; for(var i=r.length;i>0;i--) if(r[i-1].some(function(c){return c!=='';})) return i; return 0; },
    getMaxRows:function(){return this.d.max;},
    insertRowsAfter:function(a,n){this.d.max+=n;},
    setFrozenRows:function(){},
    deleteRow:function(i){ if(i<1||i>this.d.max) throw new Error('row out of range'); if(this.d.max-1<=1) throw new Error('cannot delete all non-frozen rows'); if(i<=this.d.rows.length) this.d.rows.splice(i-1,1); this.d.max--; },
    getRange:function(r,c,h,w){ h=h||1; w=w||1; var s=this.d; if(r<1||c<1||h<1||w<1||r+h-1>s.max) throw new Error('range out of bounds');
      var R={ setNumberFormat:function(){return R;}, setFontWeight:function(){return R;},
        setValue:function(v){return R.setValues([[v]]);},
        setValues:function(v){ if(v.length!==h||v.some(function(x){return x.length!==w;})) throw new Error('size mismatch');
          for(var i=0;i<h;i++) for(var j=0;j<w;j++){ var x=v[i][j]; if(String(x).length>50000) throw new Error('cell over 50000'); if(/^[=+]/.test(String(x))) throw new Error('formula written: '+x);
            while(s.rows.length<r+i) s.rows.push([]); var row=s.rows[r+i-1]; while(row.length<c+j) row.push(''); row[c+j-1]=String(x); } return R; },
        getValues:function(){ var o=[]; for(var i=0;i<h;i++){ var row=s.rows[r+i-1]||[],l=[]; for(var j=0;j<w;j++) l.push(row[c+j-1]==null?'':row[c+j-1]); o.push(l);} return o; } };
      R.getDisplayValues=R.getValues; return R; } };
  var book={ getSheetByName:function(n){return db.sheets[n]?new Sheet(n):null;}, insertSheet:function(n){ if(db.sheets[n]) throw new Error('exists'); db.sheets[n]={rows:[],max:1000}; return new Sheet(n);} };
  var hmac=function(v,k){ var s=k+'|'+v,o=[],h=2166136261; for(var r=0;r<32;r++){ for(var i=0;i<s.length;i++){h^=s.charCodeAt(i)+r;h=Math.imul(h,16777619);} o.push(h&255);} return o; };
  var now=function(){return new Date(Date.now()+(db.shift||0));};
  var g={
    console:con,
    SpreadsheetApp:{getActiveSpreadsheet:function(){return book;},flush:function(){}},
    PropertiesService:{getScriptProperties:function(){return {getProperty:function(k){return k in db.props?db.props[k]:null;},setProperty:function(k,v){db.props[k]=v;},deleteProperty:function(k){delete db.props[k];}};}},
    LockService:{getScriptLock:function(){return {tryLock:function(){return true;},waitLock:function(){},releaseLock:function(){}};}},
    CacheService:{getScriptCache:function(){return {get:function(k){return k in db.cache?db.cache[k]:null;},put:function(k,v){db.cache[k]=v;},remove:function(k){delete db.cache[k];}};}},
    Utilities:{ getUuid:function(){return ObjC.unwrap($.NSUUID.UUID.UUIDString).toLowerCase();}, computeHmacSha256Signature:hmac,
      base64EncodeWebSafe:function(b){return b.map(function(x){return ('0'+x.toString(16)).slice(-2);}).join('');},
      formatDate:function(d,tz,f){ var t=new Date(+now()+8*3600e3).toISOString(); return f==='HH:mm'?t.slice(11,16):t.slice(0,10); } },
    ScriptApp:{getService:function(){return {getUrl:function(){return db.url||'';}};}},
    HtmlService:{}
  };
  var keys=Object.keys(g);
  var api=new Function(keys.join(','),code+'\nreturn api;').apply(null,keys.map(function(k){return g[k];}));
  if(argv[3]) return new Function('api','db',readFile(argv[3]))(api,db);
  var out=api(req);
  writeFile(dbPath,JSON.stringify(db));
  return out;
}
