/**
 * 私廚餐桌：後端程式。貼到 Google 試算表的「擴充功能 > Apps Script」裡使用。
 * 菜單、敲碗、買菜清單、照片都存在這份試算表，改菜單不需要重新部署。
 * @OnlyCurrentDoc
 */

var TZ = 'Asia/Taipei';

/* 每張工作表的名稱與欄位。欄位順序就是試算表的欄順序。 */
var TABLES = {
  dishes: { sheet: '菜單', keys: ['id', 'name', 'note', 'state', 'ingredients', 'photo', 'sort'],
            heads: ['編號', '菜名', '說明', '狀態', '食材', '照片', '排序'] },
  knocks: { sheet: '敲碗', keys: ['id', 'day', 'time', 'dish', 'text', 'name', 'device', 'status'],
            heads: ['編號', '日期', '時間', '菜色編號', '想吃的菜', '名字', '裝置', '狀態'] },
  items:  { sheet: '買菜清單', keys: ['id', 'name', 'qty', 'dish', 'bought', 'sort'],
            heads: ['編號', '品項', '份量', '菜色編號', '已買', '排序'] },
  ratings: { sheet: '評分', keys: ['id', 'day', 'dish', 'text', 'device', 'rank'],
             heads: ['編號', '日期', '菜色編號', '菜名', '裝置', '評分'] },
  stock:  { sheet: '冰箱庫存', keys: ['id', 'name', 'qty', 'sort'],
            heads: ['編號', '品項', '份量', '排序'] },
  photos: { sheet: '照片', keys: ['id', 'c0', 'c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7'],
            heads: ['編號', '資料1', '資料2', '資料3', '資料4', '資料5', '資料6', '資料7', '資料8'] },
  config: { sheet: '設定', keys: ['id', 'value', 'help'],
            heads: ['項目', '內容', '說明'] }
};

var CHUNK = 45000;                       /* 試算表一格最多 50,000 字 */
var STATES = ['today', 'open', 'off'];   /* 今天煮、可敲碗、今天沒有 */
var STATUSES = ['', 'ok', 'done', 'no']; /* 等回覆、會煮、煮好了、這次不行 */
var RANKS = ['N', 'R', 'SR', 'SSR'];      /* 評分由低到高 */
var VERSION = '2';                       /* 工作表有增減時加一，舊網站更新後會自動補上 */
var MAX_PER_DEVICE = 30;
var MAX_PER_DAY = 400;

/* 第一次使用時放進去的菜單 */
var SEED = [
  { id: 'radish', name: '白蘿蔔燉雞', note: '湯清味甜，蘿蔔燉到透', photo: 'art:radish',
    ingredients: '白蘿蔔 1條\n帶骨雞腿 2支\n薑 1小塊\n青蔥 2根\n枸杞 1小把\n米酒 少許' },
  { id: 'cabbage', name: '炒高麗菜', note: '大火快炒，脆口帶蒜香', photo: 'art:cabbage',
    ingredients: '高麗菜 半顆\n蒜頭 5瓣\n紅蘿蔔 1小段' },
  { id: 'tuna', name: '鮪魚烘蛋', note: '外層焦香，裡面鬆軟', photo: 'art:tuna',
    ingredients: '雞蛋 5顆\n鮪魚罐頭 1罐\n洋蔥 半顆\n青蔥 1根' },
  { id: 'kimchi', name: '泡菜豬肉', note: '酸辣下飯，白飯多煮一點', photo: 'art:kimchi',
    ingredients: '泡菜 1盒\n五花肉片 300克\n洋蔥 半顆\n青蔥 1根\n白芝麻 少許' }
];

/* ---------- 入口 ---------- */

function doGet() {
  ready_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('私廚餐桌')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 第一次請在編輯器執行這個：授權並建立工作表。重複執行不會清掉資料。 */
function setup() {
  PropertiesService.getScriptProperties().deleteProperty('ready');
  ready_();
  console.log('完成。工作表都建好了，可以部署了。');
}

/** 網頁呼叫的唯一入口。沒有密碼：拿到網址的人都能進闆娘區編輯。 */
function api(json) {
  try {
    ready_();
    var q = JSON.parse(json);
    var has = Object.prototype.hasOwnProperty;
    var run = has.call(PUBLIC_, q.do) ? PUBLIC_[q.do] : has.call(OWNER_, q.do) ? OWNER_[q.do] : null;
    if (!run) fail_('不認得這個動作');
    var out;
    if (q.do === 'state' || q.do === 'photos') {
      out = run(q);
    } else {
      var lock = LockService.getScriptLock();
      if (!lock.tryLock(15000)) fail_('現在比較多人，請再按一次');
      try {
        run(q);
        SpreadsheetApp.flush();
      } finally {
        lock.releaseLock();
      }
    }
    if (q.do === 'photos') return JSON.stringify({ ok: true, photos: out });
    return JSON.stringify({ ok: true, state: state_(q) });
  } catch (e) {
    if (e && e.friendly) return JSON.stringify({ ok: false, error: e.friendly });
    console.error(e && e.stack ? e.stack : e);
    return JSON.stringify({ ok: false, error: '系統忙線中，請稍後再試' });
  }
}

/* ---------- 訪客可以做的事 ---------- */

var PUBLIC_ = {
  state: function () {},

  photos: function (q) {
    var want = (q.ids || []).slice(0, 12).map(String);
    var sh = sheet_('photos');
    var last = sh.getLastRow();
    var out = {};
    if (last < 2) return out;
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      var id = String(ids[i][0]);
      if (want.indexOf(id) < 0) continue;
      var row = sh.getRange(i + 2, 2, 1, 8).getValues()[0];
      out[id] = JSON.parse(row.map(function (c) { return String(c).slice(1); }).join(''));
    }
    return out;
  },

  /* 在菜單上的菜旁邊按「敲碗」 */
  knock: function (q) {
    var dish = find_('dishes', q.dish);
    if (!dish) fail_('這道菜已經不在菜單上了');
    if (dish.state === 'off') fail_('這道菜今天沒有');
    var device = device_(q);
    var day = today_();
    var rows = read_('knocks').filter(function (k) { return k.day === day; });
    var same = rows.filter(function (k) { return k.dish === dish.id; });
    if (same.some(function (k) { return k.device === device; })) return;
    limit_(rows, device);
    add_('knocks', { id: id_(), day: day, time: now_(), dish: dish.id, text: dish.name,
      name: text_(q.name, 12), device: device, status: same.length ? same[0].status : '' });
  },

  /* 許願菜單上沒有的菜 */
  wish: function (q) {
    var text = text_(q.text, 40);
    if (!text) fail_('先寫下想吃的菜');
    var device = device_(q);
    var day = today_();
    var rows = read_('knocks').filter(function (k) { return k.day === day; });
    limit_(rows, device);
    add_('knocks', { id: id_(), day: day, time: now_(), dish: '', text: text,
      name: text_(q.name, 12), device: device, status: '' });
  },

  /* 收回自己敲的碗 */
  unknock: function (q) {
    var device = device_(q);
    var day = today_();
    remove_('knocks', function (k) {
      return k.day === day && k.device === device && (q.id ? k.id === q.id : k.dish !== '' && k.dish === q.dish);
    });
  },

  /* 吃完評分：每支手機每天每道菜一次，可以改；rank 給空字串就是收回 */
  rate: function (q) {
    var rank = String(q.rank || '');
    if (rank && RANKS.indexOf(rank) < 0) fail_('評分不對');
    var dish = find_('dishes', q.dish);
    if (!dish || dish.state !== 'today') fail_('這道菜不在今日餐點裡');
    var device = device_(q);
    var day = today_();
    var mine = function (r) { return r.day === day && r.dish === dish.id && r.device === device; };
    if (!rank) return remove_('ratings', mine);
    if (patch_('ratings', mine, { rank: rank })) return;
    if (read_('ratings').filter(function (r) { return r.day === day; }).length >= MAX_PER_DAY) fail_('今天的評分已經滿了');
    add_('ratings', { id: id_(), day: day, dish: dish.id, text: dish.name, device: device, rank: rank });
  },

  /* 買菜的人勾選已買 */
  bought: function (q) {
    var ids = (q.ids || []).slice(0, 50).map(String);
    patch_('items', function (r) { return ids.indexOf(r.id) >= 0; }, { bought: q.on ? '1' : '' });
  }
};

/* ---------- 闆娘區的動作 ---------- */

var OWNER_ = {
  saveDish: function (q) {
    var d = q.dish || {};
    var name = text_(d.name, 20);
    if (!name) fail_('請填菜名');
    var old = d.id ? find_('dishes', d.id) : null;
    if (d.id && !old) fail_('這道菜已經被刪除了');
    var photo = old ? old.photo : '';
    if (d.newPhoto) {
      var id = savePhoto_(d.newPhoto);
      dropPhoto_(photo);
      photo = id;
    } else if (d.clearPhoto) {
      dropPhoto_(photo);
      photo = '';
    }
    var row = {
      id: old ? old.id : id_(), name: name, note: text_(d.note, 40),
      state: STATES.indexOf(d.state) >= 0 ? d.state : 'open',
      ingredients: lines_(d.ingredients), photo: photo,
      sort: old ? old.sort : String(nextSort_('dishes'))
    };
    if (old) patch_('dishes', function (r) { return r.id === row.id; }, row);
    else add_('dishes', row);
    syncItems_(row, old && old.ingredients !== row.ingredients);
    stamp_();
  },

  setState: function (q) {
    if (STATES.indexOf(q.state) < 0) fail_('狀態不對');
    var d = find_('dishes', q.id);
    if (!d) fail_('這道菜已經被刪除了');
    d.state = q.state;
    patch_('dishes', function (r) { return r.id === d.id; }, { state: d.state });
    syncItems_(d, false);
    stamp_();
  },

  /* 拖曳後的新順序；沒列到的菜接在後面 */
  orderDishes: function (q) {
    var want = (q.ids || []).slice(0, 300).map(String);
    var all = sorted_('dishes').map(function (d) { return d.id; });
    var ids = want.filter(function (id, i) { return all.indexOf(id) >= 0 && want.indexOf(id) === i; });
    ids = ids.concat(all.filter(function (id) { return ids.indexOf(id) < 0; }));
    var order = {};
    ids.forEach(function (id, n) { order[id] = String(n + 1); });
    patch_('dishes', function () { return true; }, function (r) { return { sort: order[r.id] || r.sort }; });
  },

  deleteDish: function (q) {
    var d = find_('dishes', q.id);
    if (!d) return;
    var day = today_();
    remove_('dishes', function (r) { return r.id === d.id; });
    remove_('items', function (r) { return r.dish === d.id; });
    remove_('ratings', function (r) { return r.dish === d.id; });
    remove_('knocks', function (r) { return r.dish === d.id && r.day === day; });
    dropPhoto_(d.photo);
    stamp_();
  },

  /* 菜單沒變，但確認今天也煮這些 */
  confirmToday: function () { stamp_(); },

  setKnock: function (q) {
    if (STATUSES.indexOf(q.status) < 0) fail_('狀態不對');
    patch_('knocks', inGroup_(q), { status: q.status });
  },

  deleteKnock: function (q) { remove_('knocks', inGroup_(q)); },

  saveItem: function (q) {
    var it = q.item || {};
    var name = text_(it.name, 20);
    if (!name) fail_('請填品項');
    var qty = text_(it.qty, 20);
    if (it.id) {
      var was = find_('items', it.id);
      if (!patch_('items', function (r) { return r.id === it.id; }, { name: name, qty: qty })) fail_('這個品項已經被刪除了');
      if (q.recipe && was.dish) recipe_(was.dish, was.name, name, qty);
    } else {
      add_('items', { id: id_(), name: name, qty: qty, dish: '', bought: '', sort: String(nextSort_('items')) });
    }
  },

  deleteItem: function (q) { remove_('items', function (r) { return r.id === q.id; }); },

  saveStock: function (q) {
    var it = q.item || {};
    var name = text_(it.name, 20);
    if (!name) fail_('請填品項');
    var qty = text_(it.qty, 20);
    if (it.id) {
      if (!patch_('stock', function (r) { return r.id === it.id; }, { name: name, qty: qty })) fail_('這個品項已經被刪除了');
    } else {
      add_('stock', { id: id_(), name: name, qty: qty, sort: String(nextSort_('stock')) });
    }
  },

  deleteStock: function (q) { remove_('stock', function (r) { return r.id === q.id; }); },

  /* 依今日餐點重列，自己加的品項會保留 */
  rebuildItems: function () {
    remove_('items', function (r) { return r.dish !== ''; });
    patch_('items', function () { return true; }, { bought: '' });
    sorted_('dishes').forEach(function (d) { syncItems_(d, true); });
  }
};

/* ---------- 給網頁的資料 ---------- */

function state_(q) {
  var day = today_();
  var device = String(q.device || '');
  var knocks = read_('knocks');
  var groups = [];
  var byKey = {};
  knocks.filter(function (k) { return k.day === day; }).forEach(function (k) {
    var key = k.dish ? 'd:' + k.dish : 'w:' + k.id;
    var g = byKey[key];
    if (!g) {
      g = byKey[key] = { id: k.id, dish: k.dish, text: k.text, status: k.status, count: 0, mine: false, who: [] };
      groups.push(g);
    }
    g.count++;
    if (device && k.device === device) g.mine = true;
    g.who.push({ name: k.name, time: k.time });
  });
  var score = function (list) {
    if (!list.length) return null;
    var sum = list.reduce(function (n, r) { return n + RANKS.indexOf(r.rank) + 1; }, 0);
    return { rank: RANKS[Math.max(0, Math.round(sum / list.length) - 1)], count: list.length };
  };
  var ratings = read_('ratings').filter(function (r) { return RANKS.indexOf(r.rank) >= 0; });
  return {
    day: day,
    updated: config_('菜單更新時間'),
    dishes: sorted_('dishes').map(function (d) {
      var all = ratings.filter(function (r) { return r.dish === d.id; });
      var now = all.filter(function (r) { return r.day === day; });
      var mine = now.filter(function (r) { return device && r.device === device; })[0];
      return { id: d.id, name: d.name, note: d.note, state: d.state, photo: d.photo, ingredients: d.ingredients,
        today: score(now), ever: score(all), mine: mine ? mine.rank : '' };
    }),
    knocks: groups,
    items: sorted_('items').map(function (r) {
      return { id: r.id, name: r.name, qty: r.qty, dish: r.dish, bought: r.bought === '1' };
    }),
    stock: sorted_('stock').map(function (r) { return { id: r.id, name: r.name, qty: r.qty }; }),
    past: knocks.filter(function (k) { return k.day !== day; }).slice(-40).reverse()
      .map(function (k) { return { day: k.day, text: k.text, name: k.name, wish: !k.dish }; })
  };
}

/* ---------- 買菜清單 ---------- */

/* 今天煮的菜：把食材放進清單。不煮了：把它的食材拿掉。 */
/* 把某道菜食材裡的一行改掉，下次重列時就會用新的寫法 */
function recipe_(dishId, old, name, qty) {
  var dish = find_('dishes', dishId);
  if (!dish) return;
  var hit = false;
  var lines = dish.ingredients.split('\n').map(function (line) {
    var m = line.trim().match(/^(\S+)\s*(.*)$/);
    if (hit || !m || m[1] !== old) return line;
    hit = true;
    return (name.replace(/\s+/g, '') + ' ' + qty).trim();
  });
  if (hit) patch_('dishes', function (r) { return r.id === dishId; }, { ingredients: lines.join('\n') });
}

function syncItems_(dish, redo) {
  var mine = read_('items').filter(function (r) { return r.dish === dish.id; });
  if (dish.state !== 'today') {
    if (mine.length) remove_('items', function (r) { return r.dish === dish.id; });
    return;
  }
  if (mine.length && !redo) return;
  var had = {};
  mine.forEach(function (r) { had[r.name] = r.bought; });
  if (mine.length) remove_('items', function (r) { return r.dish === dish.id; });
  var sort = nextSort_('items');
  dish.ingredients.split('\n').forEach(function (line) {
    var m = line.trim().match(/^(\S+)\s*(.*)$/);
    if (!m) return;
    add_('items', { id: id_(), name: m[1], qty: m[2], dish: dish.id, bought: had[m[1]] || '', sort: String(sort++) });
  });
}

/* ---------- 照片：分段存進試算表 ---------- */

function savePhoto_(p) {
  var b64 = /^[A-Za-z0-9+\/]+=*$/;
  var jpg = String(p.jpg || '');
  var mask = String(p.mask || '');
  if (!b64.test(jpg) || (mask && !b64.test(mask))) fail_('照片格式不對，請換一張');
  var body = JSON.stringify({ jpg: jpg, mask: mask, w: size_(p.w), h: size_(p.h) });
  if (body.length > CHUNK * 8) fail_('照片太大，請換一張');
  var row = { id: 'p' + id_() };
  for (var i = 0; i < 8; i++) {
    var part = body.substr(i * CHUNK, CHUNK);
    row['c' + i] = part ? 'x' + part : '';  /* 開頭加 x，避免被試算表當成公式 */
  }
  add_('photos', row);
  return row.id;
}

function dropPhoto_(id) {
  if (id && id.indexOf('art:') !== 0) remove_('photos', function (r) { return r.id === id; });
}

function size_(n) { return Math.max(1, Math.min(2000, Math.round(Number(n)) || 1)); }

/* ---------- 工具 ---------- */

function inGroup_(q) {
  var day = today_();
  return function (k) { return k.day === day && (q.dish ? k.dish === q.dish : k.dish === '' && k.id === q.id); };
}

function limit_(rows, device) {
  if (rows.length >= MAX_PER_DAY) fail_('今天的碗已經敲滿了，明天再來');
  if (rows.filter(function (k) { return k.device === device; }).length >= MAX_PER_DEVICE) fail_('你今天敲很多碗了，明天再來');
}

function device_(q) {
  var d = String(q.device || '');
  if (!/^[a-z0-9]{12,40}$/.test(d)) fail_('請重新整理頁面再試一次');
  return d;
}

/* 去掉換行與多餘空白；開頭的 = + - @ 換成全形，避免被試算表當成公式執行 */
function text_(s, max) {
  var t = String(s == null ? '' : s).replace(/[\u0000-\u001f\u007f\s]+/g, ' ').trim();
  t = Array.from(t).slice(0, max).join('');
  return t.replace(/^[=+\-@']/, function (c) { return { '=': '＝', '+': '＋', '-': '－', '@': '＠', "'": '’' }[c]; });
}

function lines_(s) {
  return String(s == null ? '' : s).split(/\r?\n/).map(function (l) { return text_(l, 40); })
    .filter(Boolean).slice(0, 30).join('\n');
}

function fail_(msg) { var e = new Error(msg); e.friendly = msg; throw e; }
function id_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm'); }
function stamp_() { setConfig_('菜單更新時間', today_() + ' ' + now_()); }

/* ---------- 試算表讀寫 ---------- */

function sheet_(t) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABLES[t].sheet); }

function read_(t) {
  var keys = TABLES[t].keys;
  var sh = sheet_(t);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, keys.length).getDisplayValues().map(function (row) {
    var o = {};
    keys.forEach(function (k, i) { o[k] = row[i]; });
    return o;
  });
}

function sorted_(t) { return read_(t).sort(function (a, b) { return Number(a.sort) - Number(b.sort); }); }

function find_(t, id) { return read_(t).filter(function (r) { return r.id === id; })[0] || null; }

function nextSort_(t) {
  return read_(t).reduce(function (m, r) { return Math.max(m, Number(r.sort) || 0); }, 0) + 1;
}

function add_(t, o) {
  var keys = TABLES[t].keys;
  var sh = sheet_(t);
  var at = sh.getLastRow() + 1;
  if (at > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
  sh.getRange(at, 1, 1, keys.length).setNumberFormat('@')
    .setValues([keys.map(function (k) { return o[k] == null ? '' : String(o[k]); })]);
}

function patch_(t, match, change) {
  var keys = TABLES[t].keys;
  var sh = sheet_(t);
  var n = 0;
  read_(t).forEach(function (r, i) {
    if (!match(r)) return;
    n++;
    var c = typeof change === 'function' ? change(r) : change;
    keys.forEach(function (k, col) {
      if (k in c && String(c[k]) !== r[k]) {
        sh.getRange(i + 2, col + 1).setNumberFormat('@').setValue(String(c[k]));
      }
    });
  });
  return n;
}

function remove_(t, match) {
  var sh = sheet_(t);
  var last = sh.getLastRow();
  if (last < 2) return;
  /* 照片只需要比對編號，不必讀出整張內容 */
  var rows = t === 'photos'
    ? sh.getRange(2, 1, last - 1, 1).getDisplayValues().map(function (r) { return { id: r[0] }; })
    : read_(t);
  for (var i = rows.length - 1; i >= 0; i--) {
    if (!match(rows[i])) continue;
    if (sh.getMaxRows() <= 2) sh.insertRowsAfter(sh.getMaxRows(), 100);
    sh.deleteRow(i + 2);
  }
}

function config_(key) {
  var r = find_('config', key);
  return r ? r.value.trim() : '';
}

function setConfig_(key, value) {
  if (!patch_('config', function (r) { return r.id === key; }, { value: value })) add_('config', { id: key, value: value, help: '' });
}

/* 建立缺少的工作表；已經有的不會動 */
function ready_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('ready') === VERSION) return;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (props.getProperty('ready') === VERSION) return;
    var book = SpreadsheetApp.getActiveSpreadsheet();
    var made = {};
    Object.keys(TABLES).forEach(function (t) {
      var def = TABLES[t];
      if (book.getSheetByName(def.sheet)) return;
      var sh = book.insertSheet(def.sheet);
      sh.getRange(1, 1, sh.getMaxRows(), def.keys.length).setNumberFormat('@');
      sh.getRange(1, 1, 1, def.heads.length).setValues([def.heads]).setFontWeight('bold');
      sh.setFrozenRows(1);
      made[t] = true;
    });
    if (made.config) {
      add_('config', { id: '菜單更新時間', value: '', help: '系統自動記錄' });
    }
    if (made.dishes) {
      SEED.forEach(function (d, i) {
        var row = { id: d.id, name: d.name, note: d.note, state: 'today', ingredients: d.ingredients, photo: d.photo, sort: String(i + 1) };
        add_('dishes', row);
        if (made.items) syncItems_(row, false);
      });
      stamp_();
    }
    SpreadsheetApp.flush();
    props.setProperty('ready', VERSION);
  } finally {
    lock.releaseLock();
  }
}
