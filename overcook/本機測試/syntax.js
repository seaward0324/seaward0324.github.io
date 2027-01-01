ObjC.import('Foundation');
function run(a){ var s=ObjC.unwrap($.NSString.stringWithContentsOfFileEncodingError(a[0],$.NSUTF8StringEncoding,null)); var m=s.match(/<script>([\s\S]*)<\/script>/)[1]; try{ new Function(m); return '整頁語法正確'; }catch(e){ return '語法錯誤：'+e.message; } }
