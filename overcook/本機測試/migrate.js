var r=JSON.parse(api(JSON.stringify({do:'state',device:'aaaaaaaaaaaaaa'})));
var o=[r.ok?'更新後可正常開啟':'更新後開不起來 '+r.error, '菜單 '+r.state.dishes.length+' 道、食材 '+r.state.items.length+' 項', '補上的工作表：'+['評分','冰箱庫存'].filter(function(n){return db.sheets[n];}).join('、')];
r=JSON.parse(api(JSON.stringify({do:'rate',dish:r.state.dishes[0].id,rank:'SSR',device:'aaaaaaaaaaaaaa'}))); o.push(r.ok?'舊資料上可以評分':r.error); return o.join('\n');
