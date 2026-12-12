/**
 * Burhanuddin BBQ Restaurant: public shop + order inbox.
 *
 * Paste this into the sheet: Extensions > Apps Script, replace everything, Save.
 * Then Deploy > New deployment > type "Web app":
 *   Execute as: Me
 *   Who has access: Anyone
 * The Web app URL is your PUBLIC SHOP LINK: anyone can open it and order, no sign-in.
 * Also paste it into the Settings tab, cell B2 (the Claude dashboard uses it too).
 *
 * Prices always come from the Menu tab (so nobody can change them).
 * Orders land in the "Web Orders" tab; your open dashboard moves them to the kitchen.
 */

function doGet(e) {
  var p = (e && e.parameter) || {};
  // Restaurant screen (kitchen + rider), protected by the Kitchen PIN in Settings.
  if (p.kitchen !== undefined) {
    return HtmlService.createHtmlOutput(kitchenHtml())
      .setTitle('Burhanuddin BBQ Restaurant: Kitchen')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  // No order in the link: show the public shop page.
  if (!p.items) {
    return HtmlService.createHtmlOutput(shopHtml())
      .setTitle('Burhanuddin BBQ Restaurant')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      // Lets burhanuddin.online show this shop inside its page (iframe).
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  // Old way: the Claude dashboard sends the order inside the link.
  var back = String(p.back || '');
  if (!/^https:\/\/claude\.ai\//.test(back)) back = '';
  var r = saveOrder({ name: p.name, address: p.address, phone: p.phone, items: p.items, token: p.token });
  if (!r.ok) return page('That order did not work', r.error, back);
  return page('Order received! 🔥',
    'Thank you, ' + r.name + '. Your order (' + r.items + ', Rs ' + r.total + ') has been sent to the kitchen. ' +
    'Go back to the Burhanuddin BBQ Restaurant tab to watch it get cooked and delivered.', back);
}

function readMenu() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rows = ss.getSheetByName('Menu').getDataRange().getValues().slice(1);
  return rows.filter(function (r) { return r[1]; }).map(function (r) {
    var was = Number(r[3]) || 0, off = Math.max(0, Number(r[7]) || 0);
    return { id: String(r[0]), name: String(r[1]), emoji: String(r[2] || '🍽️'), was: was, off: off,
      price: Math.max(0, was - off), description: String(r[4] || ''), section: String(r[5] || 'Menu'), tag: String(r[6] || ''),
      photo: /^https:\/\/[^\s"'<>]+$/.test(String(r[8] || '').trim()) ? String(r[8]).trim() : '' };
  });
}

/* Called by the shop page. */
function getShop() {
  var deals = [];
  var d = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Deals');
  if (d && d.getLastRow() > 1) {
    deals = d.getRange(2, 1, d.getLastRow() - 1, 8).getValues()
      .filter(function (r) { return r[1] && !/^no$/i.test(String(r[7]).trim()); })
      .map(function (r) { return { emoji: String(r[0] || '🎉'), title: String(r[1]), sub: String(r[2] || '') }; });
  }
  return { menu: readMenu(), deals: deals };
}

/* Called by the shop page. */
function placeOrder(o) {
  o = o || {};
  o.token = Utilities.getUuid().replace(/-/g, '');
  return saveOrder(o);
}

function saveOrder(o) {
  var name = clean(o.name, 60), address = clean(o.address, 160), phone = clean(o.phone, 30);
  var token = String(o.token || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 40);
  if (!name || !address || !token || !o.items) return { ok: false, error: 'Please fill in your name, address and pick some food.' };
  if (phone.replace(/\D/g, '').length < 10) return { ok: false, error: 'Please write your phone number so the rider can call you.' };

  var menu = {};
  readMenu().forEach(function (m) { menu[m.id] = m; });
  var lines = [], total = 0, count = 0;
  String(o.items).split(',').forEach(function (part) {
    var bits = part.split(':');
    var item = menu[String(bits[0]).trim()];
    var qty = Math.floor(Number(bits[1]));
    if (!item || !(qty > 0) || qty > 50) return;
    lines.push(qty + ' × ' + item.name);
    total += item.price * qty;
    count += qty;
  });
  if (!lines.length || count > 100) return { ok: false, error: 'That food was not found on the menu. Please try again.' };

  var items = lines.join(', ');
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Web Orders');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var n = Math.max(1, sheet.getLastRow() - 1);
    var tokens = sheet.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); });
    if (tokens.indexOf(token) === -1) {
      var time = Utilities.formatDate(new Date(), 'Asia/Karachi', 'd MMM, h:mm a');
      sheet.appendRow([token, time, name, address, items, total, phone, '', 'New', '']);
      emailOrder('Web order', name, address, phone, items, total, time);
    }
  } finally {
    lock.releaseLock();
  }
  return { ok: true, token: token, name: name, items: items, total: total };
}

/* Called by the shop page every few seconds: how is my order doing? */
function getStatus(token) {
  token = String(token || '').replace(/[^A-Za-z0-9]/g, '');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var w = ss.getSheetByName('Web Orders');
  if (!token || !w || w.getLastRow() < 2) return { status: 'New' };
  var mine = null;
  w.getRange(2, 1, w.getLastRow() - 1, 10).getValues().forEach(function (r) { if (String(r[0]) === token) mine = r; });
  if (!mine) return { status: 'New' };
  if (String(mine[8] || '').trim()) return { status: String(mine[8]).trim(), rider: String(mine[9] || '') };
  var o = ss.getSheetByName('Orders');
  if (!o || o.getLastRow() < 2) return { status: 'New' };
  var found = null;
  o.getRange(2, 1, o.getLastRow() - 1, 8).getValues().forEach(function (r) {
    if (String(r[2]) === String(mine[2]) && String(r[4]) === String(mine[4]) && Number(r[5]) === Number(mine[5])) found = r;
  });
  return found ? { status: String(found[6] || 'New'), id: String(found[0]), rider: String(found[7] || '') } : { status: 'New' };
}

/* ---------- Order emails ---------- */

/* Who gets the email: Settings tab row "Order email" (column B), or the sheet owner if empty. */
function orderEmailTo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName('Settings');
  if (s) {
    var rows = s.getDataRange().getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]).trim().toLowerCase() === 'order email' && String(rows[i][1]).indexOf('@') > 0) {
        return String(rows[i][1]).trim();
      }
    }
  }
  return Session.getEffectiveUser().getEmail();
}

function emailOrder(kind, name, address, phone, items, total, time) {
  try {
    MailApp.sendEmail({
      to: orderEmailTo(),
      subject: '🔥 New order: ' + name + ' (Rs ' + total + ')',
      body: kind + ' at ' + time + '\n\nCustomer: ' + name + '\nAddress: ' + address +
        (phone ? '\nPhone: ' + phone : '') + '\nFood: ' + items + '\nTotal: Rs ' + total +
        '\n\nOpen the Burhanuddin BBQ Restaurant dashboard to start cooking.'
    });
  } catch (err) { console.log('Email failed: ' + err); }
}

/* Run this ONCE from the Apps Script editor (pick it in the top bar, press Run).
   It checks the Orders tab every minute and emails about orders placed inside the dashboard. */
function setupEmailTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'checkNewOrders') ScriptApp.deleteTrigger(t);
  });
  PropertiesService.getScriptProperties().deleteProperty('seenOrders');
  checkNewOrders(); // remembers today's orders without emailing them
  ScriptApp.newTrigger('checkNewOrders').timeBased().everyMinutes(1).create();
}

function checkNewOrders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('seenOrders');
  var first = raw === null;
  var seen = first ? {} : JSON.parse(raw);

  // Web orders were already emailed when they came in, so skip their copies in the Orders tab.
  var web = {};
  var w = ss.getSheetByName('Web Orders');
  if (w && w.getLastRow() > 1) {
    w.getRange(2, 1, w.getLastRow() - 1, 6).getValues().forEach(function (r) {
      web[String(r[2]) + '|' + String(r[4]) + '|' + Number(r[5])] = true;
    });
  }

  var o = ss.getSheetByName('Orders');
  if (!o || o.getLastRow() < 2) { props.setProperty('seenOrders', JSON.stringify(seen)); return; }
  var rows = o.getRange(2, 1, o.getLastRow() - 1, 8).getValues();
  var still = {};
  rows.forEach(function (r) {
    var id = String(r[0]).trim();
    if (!id || !r[2]) return;
    still[id] = true;
    if (seen[id]) return;
    seen[id] = true;
    if (first || web[String(r[2]) + '|' + String(r[4]) + '|' + Number(r[5])]) return;
    emailOrder('Order #' + id, String(r[2]), String(r[3]), '', String(r[4]), Number(r[5]) || 0, String(r[1]));
  });
  // Forget orders that were cleared from the sheet, so the list stays small.
  Object.keys(seen).forEach(function (id) { if (!still[id]) delete seen[id]; });
  props.setProperty('seenOrders', JSON.stringify(seen));
}

function clean(v, max) {
  return String(v || '').replace(/[<>]/g, '').trim().slice(0, max);
}

function page(title, text, back) {
  var html = '<!doctype html><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<div style="font-family:system-ui,sans-serif;max-width:520px;margin:12vh auto;padding:24px;border-radius:16px;' +
    'background:#1d1512;color:#fff3e8;text-align:center">' +
    '<div style="font-size:56px">🔥</div><h1 style="margin:8px 0">' + title + '</h1><p style="font-size:17px;line-height:1.5">' + text + '</p>' +
    (back ? '<p><a href="' + back + '" target="_top" style="display:inline-block;margin-top:12px;padding:12px 20px;border-radius:999px;' +
      'background:linear-gradient(135deg,#ff8a1f,#ff3d2e);color:#fff;text-decoration:none;font-weight:700">Back to the restaurant</a></p>' : '') +
    '</div>';
  return HtmlService.createHtmlOutput(html).setTitle('Burhanuddin BBQ Restaurant')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- The public shop page (what customers see) ---------- */
function shopHtml() {
  return `<link href="https://fonts.googleapis.com/css2?family=Bungee&family=Fredoka:wght@500;700&display=swap" rel="stylesheet">
<style>
:root{--bg:#120c0a;--card:#1d1512;--line:#3a2a22;--text:#fff3e8;--muted:#c9ab95;--fire:#ff8a1f;--fire2:#ff3d2e;--ok:#3ddc84}
*{box-sizing:border-box}html,body{margin:0;background:var(--bg);color:var(--text);font:16px/1.45 Fredoka,system-ui,sans-serif}
[hidden]{display:none!important}
header{padding:22px 16px 14px;text-align:center;background:radial-gradient(120% 90% at 50% 0%,#4a1a0a 0%,var(--bg) 70%)}
h1{font-family:Bungee,sans-serif;font-weight:400;font-size:clamp(20px,6vw,40px);margin:0;letter-spacing:.5px;text-shadow:0 0 18px rgba(255,120,30,.55)}
.tag{color:var(--muted);margin:4px 0 0}
main{max-width:760px;margin:0 auto;padding:0 16px 140px}
.deals{display:flex;gap:10px;overflow-x:auto;padding:6px 0 4px;scroll-snap-type:x mandatory}
.deal{flex:0 0 82%;scroll-snap-align:start;border-radius:16px;padding:14px 16px;background:linear-gradient(135deg,#ff8a1f,#ff3d2e);color:#fff}
.deal b{display:block;font-size:19px}
.nav{position:sticky;top:0;z-index:5;display:flex;gap:8px;overflow-x:auto;padding:10px 0;background:var(--bg)}
.nav a{flex:0 0 auto;padding:7px 14px;border-radius:999px;border:1px solid var(--line);color:var(--text);text-decoration:none;font-weight:700}
h2{font-family:Bungee,sans-serif;font-weight:400;font-size:22px;margin:22px 0 10px;color:var(--fire)}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:12px}
.item{background:var(--card);border:1px solid var(--line);border-radius:18px;padding:14px;display:flex;flex-direction:column;gap:6px}
.emoji{font-size:44px;line-height:1;filter:drop-shadow(0 0 10px rgba(255,120,30,.5))}
.photo{width:calc(100% + 28px);margin:-14px -14px 4px;aspect-ratio:4/3;object-fit:cover;border-radius:18px 18px 0 0;display:block;transition:transform .3s}
.item{overflow:hidden}.item:hover .photo{transform:scale(1.05)}
.emoji.small{position:absolute;opacity:0;pointer-events:none}
.name{font-weight:700;font-size:18px}.desc{color:var(--muted);font-size:14px;flex:1}
.ribbon{align-self:flex-start;font-size:12px;font-weight:700;padding:2px 9px;border-radius:999px;background:#3a1d10;color:#ffb070}
.row{display:flex;align-items:center;justify-content:space-between;gap:8px}
.price{font-weight:700;font-size:18px}.was{color:var(--muted);text-decoration:line-through;font-size:14px;margin-left:6px}
.step{display:flex;align-items:center;gap:8px}
button{font:inherit;cursor:pointer;border:0}
.btn{min-width:40px;height:40px;border-radius:12px;background:#2c201b;color:var(--text);font-size:20px;font-weight:700}
.add{padding:0 16px;background:linear-gradient(135deg,var(--fire),var(--fire2));color:#fff;font-size:16px}
.bar{position:fixed;left:0;right:0;bottom:0;z-index:9;padding:12px 16px calc(12px + env(safe-area-inset-bottom));background:rgba(18,12,10,.96);border-top:1px solid var(--line)}
.bar .in{max-width:760px;margin:0 auto;display:flex;align-items:center;gap:12px}
.big{flex:1;height:50px;border-radius:999px;background:linear-gradient(135deg,var(--fire),var(--fire2));color:#fff;font-weight:700;font-size:17px;box-shadow:0 0 22px rgba(255,90,30,.45)}
.big:disabled{opacity:.45;box-shadow:none}
.sheet{position:fixed;inset:0;z-index:20;background:rgba(0,0,0,.6);display:flex;align-items:flex-end;justify-content:center}
.panel{width:100%;max-width:560px;max-height:92vh;overflow:auto;background:var(--card);border-radius:22px 22px 0 0;padding:18px 16px 24px}
.panel h3{font-family:Bungee,sans-serif;font-weight:400;margin:0 0 10px}
.line{display:flex;justify-content:space-between;gap:8px;padding:6px 0;border-bottom:1px dashed var(--line)}
label{display:block;margin:12px 0 4px;color:var(--muted);font-size:14px}
input,textarea{width:100%;padding:12px;border-radius:12px;border:1px solid var(--line);background:#120c0a;color:var(--text);font:inherit}
.err{color:#ff7a6b;margin:10px 0 0}
.steps{display:flex;justify-content:space-between;margin:16px 0}
.steps div{flex:1;text-align:center;font-size:12px;color:var(--muted)}
.steps span{display:block;font-size:28px;opacity:.3}
.steps .on span{opacity:1}.steps .on{color:var(--text);font-weight:700}
.link{background:none;color:var(--muted);text-decoration:underline;margin-top:12px}
/* extra cool */
header{position:relative;overflow:hidden}
#embers{position:absolute;inset:0;width:100%;height:100%;pointer-events:none}
header h1,header p{position:relative}
h1{animation:glow 1.6s ease-in-out infinite alternate}
@keyframes glow{from{text-shadow:0 0 12px rgba(255,120,30,.5)}to{text-shadow:0 0 26px rgba(255,80,20,.95),0 0 4px #ffd35a}}
.item{transition:transform .2s,box-shadow .2s,border-color .2s}
.item:hover{transform:translateY(-4px);border-color:var(--fire);box-shadow:0 10px 28px rgba(255,100,30,.35)}
.item:hover .emoji{animation:wiggle .5s ease-in-out}
@keyframes wiggle{25%{transform:rotate(-12deg) scale(1.15)}75%{transform:rotate(12deg) scale(1.15)}}
.big:not(:disabled){background:linear-gradient(90deg,#ff8a1f,#ff3d2e,#ffb347,#ff8a1f);background-size:300% 100%;animation:lava 3s linear infinite}
@keyframes lava{to{background-position:-300% 0}}
.fly{position:fixed;z-index:99;font-size:44px;pointer-events:none;transition:transform .7s cubic-bezier(.5,-.4,.7,1),opacity .7s}
.bar.bump{animation:bump .4s}
@keyframes bump{40%{transform:translateY(-8px)}}
.party{position:fixed;top:-50px;z-index:100;font-size:30px;pointer-events:none;animation:fall linear forwards}
@keyframes fall{to{transform:translateY(115vh) rotate(720deg)}}
.steps .on:last-of-type span,.steps .now span{animation:pulse 1s ease-in-out infinite}
@keyframes pulse{50%{transform:scale(1.3)}}
@media(prefers-reduced-motion:reduce){h1,.big,.steps span{animation:none!important}.fly,.party,#embers{display:none}}
</style>
<header><canvas id="embers"></canvas><h1>🔥 Burhanuddin BBQ 🔥</h1><p class="tag">Hot off the grill, straight to your door</p></header>
<main>
  <div class="deals" id="deals"></div>
  <nav class="nav" id="nav"></nav>
  <div id="menu"><p class="tag">Lighting the grill…</p></div>
</main>
<div class="bar"><div class="in"><div><div class="tag" style="margin:0" id="count">Cart is empty</div><b id="sum">Rs 0</b></div><button class="big" id="go" disabled>Order now</button></div></div>

<div class="sheet" id="checkout" hidden><div class="panel">
  <h3>Your order</h3><div id="lines"></div>
  <div class="line"><b>Total</b><b id="total"></b></div>
  <label for="nm">Your name</label><input id="nm" maxlength="60" autocomplete="name">
  <label for="ad">Delivery address</label><textarea id="ad" rows="2" maxlength="160" autocomplete="street-address"></textarea>
  <label for="ph">Phone (so the rider can call)</label><input id="ph" maxlength="30" inputmode="tel" autocomplete="tel">
  <p class="err" id="err" hidden></p>
  <div style="display:flex;gap:10px;margin-top:16px"><button class="btn" style="padding:0 16px" id="back">Back</button><button class="big" id="send">Send to the kitchen 🔥</button></div>
</div></div>

<div class="sheet" id="track" hidden><div class="panel" style="text-align:center">
  <div style="font-size:56px">🔥</div><h3>Order received!</h3>
  <p id="tsum"></p>
  <div class="steps" id="steps"></div>
  <p class="tag" id="tmsg">The kitchen will start soon.</p>
  <button class="link" id="again">Order something else</button>
</div></div>

<script>
var menu = [], cart = {}, token = '', timer = null;
var STEPS = [['New','🧾','Got it'],['Cooking','🔥','Cooking'],['Ready','🍱','Ready'],['On the way','🛵','On the way'],['Delivered','🏠','Delivered']];
function $(id){return document.getElementById(id);}
function el(tag, cls, text){var e=document.createElement(tag); if(cls) e.className=cls; if(text!=null) e.textContent=text; return e;}
function rs(n){return 'Rs ' + Number(n).toLocaleString();}

google.script.run.withSuccessHandler(function(shop){
  menu = shop.menu || [];
  var dl = $('deals');
  (shop.deals||[]).forEach(function(d){var c=el('div','deal'); c.appendChild(el('b',null,d.emoji+' '+d.title)); c.appendChild(el('span',null,d.sub)); dl.appendChild(c);});
  render();
  try { var t = localStorage.getItem('bbqToken'); if (t) { token = t; showTrack(localStorage.getItem('bbqSum') || ''); } } catch(e) {}
}).withFailureHandler(function(){ $('menu').textContent = 'The menu could not load. Please refresh the page.'; }).getShop();

function render(){
  var box=$('menu'), nav=$('nav'); box.textContent=''; nav.textContent='';
  var secs=[]; menu.forEach(function(m){ if(secs.indexOf(m.section)<0) secs.push(m.section); });
  secs.forEach(function(s, i){
    var a=el('a',null,s); a.href='#s'+i; nav.appendChild(a);
    var h=el('h2',null,s); h.id='s'+i; box.appendChild(h);
    var g=el('div','grid'); box.appendChild(g);
    menu.filter(function(m){return m.section===s;}).forEach(function(m){
      var c=el('div','item');
      if(m.photo){var im=el('img','photo'); im.src=m.photo; im.alt=m.name; im.loading='lazy'; c.appendChild(im);}
      c.appendChild(el('div','emoji'+(m.photo?' small':''),m.emoji));
      if(m.off>0) c.appendChild(el('span','ribbon',rs(m.off)+' OFF')); else if(m.tag) c.appendChild(el('span','ribbon',m.tag));
      c.appendChild(el('div','name',m.name));
      if(m.description) c.appendChild(el('div','desc',m.description));
      var r=el('div','row'), p=el('div'); p.appendChild(el('span','price',rs(m.price))); if(m.off>0) p.appendChild(el('span','was',rs(m.was)));
      r.appendChild(p); r.appendChild(stepper(m)); c.appendChild(r); g.appendChild(c);
    });
  });
  bar();
}
function stepper(m){
  var w=el('div','step'), q=cart[m.id]||0;
  if(!q){var b=el('button','btn add','Add'); b.onclick=function(){cart[m.id]=1; render();}; w.appendChild(b); return w;}
  var minus=el('button','btn','−'); minus.setAttribute('aria-label','One less '+m.name); minus.onclick=function(){cart[m.id]=q-1; if(!cart[m.id]) delete cart[m.id]; render();};
  var plus=el('button','btn','+'); plus.setAttribute('aria-label','One more '+m.name); plus.onclick=function(){cart[m.id]=Math.min(50,q+1); render();};
  w.appendChild(minus); w.appendChild(el('b',null,String(q))); w.appendChild(plus); return w;
}
function totals(){var n=0,t=0; menu.forEach(function(m){var q=cart[m.id]||0; n+=q; t+=q*m.price;}); return {n:n,t:t};}
function bar(){var x=totals(); $('count').textContent = x.n ? x.n+' item'+(x.n>1?'s':'')+' in cart' : 'Cart is empty'; $('sum').textContent=rs(x.t); $('go').disabled=!x.n;}

$('go').onclick=function(){
  var l=$('lines'); l.textContent='';
  menu.forEach(function(m){var q=cart[m.id]; if(!q) return; var r=el('div','line'); r.appendChild(el('span',null,q+' × '+m.emoji+' '+m.name)); r.appendChild(el('span',null,rs(q*m.price))); l.appendChild(r);});
  $('total').textContent=rs(totals().t); $('err').hidden=true; $('checkout').hidden=false;
  try { $('nm').value = $('nm').value || localStorage.getItem('bbqName') || ''; $('ad').value = $('ad').value || localStorage.getItem('bbqAddr') || ''; $('ph').value = $('ph').value || localStorage.getItem('bbqPhone') || ''; } catch(e) {}
};
$('back').onclick=function(){$('checkout').hidden=true;};
$('send').onclick=function(){
  var name=$('nm').value.trim(), addr=$('ad').value.trim(), phone=$('ph').value.trim();
  if(!name||!addr){ $('err').textContent='Please write your name and address.'; $('err').hidden=false; return; }
  if(phone.replace(/\\D/g,'').length<10){ $('err').textContent='Please write your phone number so the rider can call you.'; $('err').hidden=false; return; }
  var items=Object.keys(cart).map(function(id){return id+':'+cart[id];}).join(',');
  var b=$('send'); b.disabled=true; b.textContent='Sending…';
  google.script.run.withSuccessHandler(function(r){
    b.disabled=false; b.textContent='Send to the kitchen 🔥';
    if(!r||!r.ok){ $('err').textContent=(r&&r.error)||'Something went wrong. Please try again.'; $('err').hidden=false; return; }
    try { localStorage.setItem('bbqName',name); localStorage.setItem('bbqAddr',addr); localStorage.setItem('bbqPhone',phone); localStorage.setItem('bbqToken',r.token); localStorage.setItem('bbqSum',r.items+' · '+rs(r.total)); } catch(e) {}
    token=r.token; cart={}; render(); party(); $('checkout').hidden=true; showTrack(r.items+' · '+rs(r.total));
  }).withFailureHandler(function(){ b.disabled=false; b.textContent='Send to the kitchen 🔥'; $('err').textContent='Could not reach the kitchen. Please try again.'; $('err').hidden=false; })
    .placeOrder({name:name,address:addr,phone:phone,items:items});
};
function showTrack(sum){ $('tsum').textContent=sum; paint('New',''); $('track').hidden=false; poll(); }
function poll(){
  clearTimeout(timer);
  google.script.run.withSuccessHandler(function(s){ paint(s.status, s.rider); if(s.status!=='Delivered') timer=setTimeout(poll,10000); })
    .withFailureHandler(function(){ timer=setTimeout(poll,20000); }).getStatus(token);
}
function paint(status, rider){
  var at=0; STEPS.forEach(function(s,i){ if(s[0]===status) at=i; });
  var box=$('steps'); box.textContent='';
  STEPS.forEach(function(s,i){var d=el('div',i<=at?'on':''); d.appendChild(el('span',null,s[1])); d.appendChild(document.createTextNode(s[2])); box.appendChild(d);});
  var msg=['The kitchen will start soon.','Your food is on the grill!','Packed and ready.','The rider'+(rider?' ('+rider+')':'')+' is on the way!','Delivered. Enjoy your meal! 😋'][at];
  $('tmsg').textContent=msg;
}
/* extra cool: embers, flying food, party */
(function(){
  var c=$('embers'),x=c.getContext('2d'),W=0,H=0,ps=[];
  function size(){W=c.width=c.offsetWidth;H=c.height=c.offsetHeight;}
  size();window.addEventListener('resize',size);
  for(var i=0;i<40;i++)ps.push({x:Math.random()*W,y:Math.random()*H,v:.3+Math.random()*1.2,r:1+Math.random()*2.5,a:Math.random()});
  (function tick(){x.clearRect(0,0,W,H);ps.forEach(function(p){p.y-=p.v;p.x+=Math.sin(p.y/20)*.4;if(p.y<-5){p.y=H+5;p.x=Math.random()*W;}x.fillStyle='rgba(255,'+(120+Math.floor(p.a*100))+',40,'+(0.4+p.a*0.6)+')';x.beginPath();x.arc(p.x,p.y,p.r,0,7);x.fill();});requestAnimationFrame(tick);})();
})();
document.addEventListener('click',function(e){
  var b=e.target.closest&&e.target.closest('button');
  if(!b||!(b.classList.contains('add')||b.textContent==='+'))return;
  var it=b.closest('.item'); if(!it)return;
  var em=it.querySelector('.emoji'), r=em.getBoundingClientRect(), t=$('sum').getBoundingClientRect();
  var f=el('div','fly',em.textContent); f.style.left=r.left+'px'; f.style.top=r.top+'px'; document.body.appendChild(f);
  requestAnimationFrame(function(){f.style.transform='translate('+(t.left-r.left)+'px,'+(t.top-r.top)+'px) scale(.3)';f.style.opacity='.2';});
  setTimeout(function(){f.remove();var bar=document.querySelector('.bar');bar.classList.remove('bump');void bar.offsetWidth;bar.classList.add('bump');},700);
},true);
function party(){
  var foods=['🍢','🍗','🔥','🫓','🥤','🎉','⭐','🍮'];
  for(var i=0;i<40;i++){var d=el('div','party',foods[i%foods.length]);d.style.left=Math.random()*100+'vw';d.style.animationDuration=(1.8+Math.random()*1.8)+'s';d.style.animationDelay=(Math.random()*.6)+'s';document.body.appendChild(d);(function(n){setTimeout(function(){n.remove();},4500);})(d);}
}
$('again').onclick=function(){ clearTimeout(timer); try{localStorage.removeItem('bbqToken');}catch(e){} token=''; $('track').hidden=true; };
</script>
`;
}

/* ---------- Restaurant screen: kitchen + rider, works on any phone ---------- */

var STATUSES = ['New', 'Cooking', 'Ready', 'On the way', 'Delivered'];

function kitchenPin() {
  var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Settings');
  if (!s) return '';
  var rows = s.getDataRange().getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === 'kitchen pin') return String(rows[i][1]).trim();
  }
  return '';
}

function checkPin(pin) {
  var real = kitchenPin();
  if (!real || String(pin || '').trim() !== real) throw new Error('Wrong PIN');
}

/* Every order: from the Orders tab (Claude app + imported web orders) and the Web Orders tab, newest first. */
function getKitchen(pin) {
  checkPin(pin);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var list = [];
  var o = ss.getSheetByName('Orders');
  var oRows = (o && o.getLastRow() > 1) ? o.getRange(2, 1, o.getLastRow() - 1, 8).getValues() : [];
  oRows.forEach(function (r) {
    if (!r[0] || !r[2]) return;
    list.push({ id: String(r[0]), token: '', num: String(r[0]), time: String(r[1]), customer: String(r[2]), address: String(r[3]),
      items: String(r[4]), total: Number(r[5]) || 0, phone: '', status: String(r[6] || '').trim() || 'New', rider: String(r[7] || '') });
  });
  var w = ss.getSheetByName('Web Orders');
  var wRows = (w && w.getLastRow() > 1) ? w.getRange(2, 1, w.getLastRow() - 1, 10).getValues() : [];
  wRows.forEach(function (r) {
    if (!r[0]) return;
    var match = null;
    list.forEach(function (x) { if (!x.token && x.customer === String(r[2]) && x.items === String(r[4]) && x.total === (Number(r[5]) || 0)) match = x; });
    var wStatus = String(r[8] || '').trim();
    if (match) {
      match.token = String(r[0]); match.phone = String(r[6] || '');
      if (wStatus && STATUSES.indexOf(wStatus) > STATUSES.indexOf(match.status)) { match.status = wStatus; match.rider = String(r[9] || '') || match.rider; }
    } else {
      list.push({ id: '', token: String(r[0]), num: 'W' + (list.length + 1), time: String(r[1]), customer: String(r[2]), address: String(r[3]),
        items: String(r[4]), total: Number(r[5]) || 0, phone: String(r[6] || ''), status: wStatus || 'New', rider: String(r[9] || '') });
    }
  });
  list.forEach(function (x) { x.key = x.id ? 'o' + x.id : 'w' + x.token; });
  return list.reverse().slice(0, 100);
}

function setOrderStatus(pin, id, token, status, rider) {
  checkPin(pin);
  if (STATUSES.indexOf(status) < 0) throw new Error('Unknown status');
  rider = clean(rider, 40);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (id) {
    var o = ss.getSheetByName('Orders');
    var ids = o.getRange(2, 1, o.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) { o.getRange(i + 2, 7, 1, 2).setValues([[status, rider]]); break; }
  }
  if (token) {
    var w = ss.getSheetByName('Web Orders');
    var tokens = w.getRange(2, 1, w.getLastRow() - 1, 1).getValues();
    for (var j = 0; j < tokens.length; j++) if (String(tokens[j][0]) === String(token)) { w.getRange(j + 2, 9, 1, 2).setValues([[status, rider]]); break; }
  }
  return getKitchen(pin);
}

function kitchenHtml() {
  return `<link href="https://fonts.googleapis.com/css2?family=Bungee&family=Fredoka:wght@500;700&display=swap" rel="stylesheet">
<style>
:root{--bg:#120c0a;--card:#1d1512;--line:#3a2a22;--text:#fff3e8;--muted:#c9ab95;--fire:#ff8a1f;--fire2:#ff3d2e;--ok:#3ddc84}
*{box-sizing:border-box}html,body{margin:0;background:var(--bg);color:var(--text);font:16px/1.45 Fredoka,system-ui,sans-serif}
[hidden]{display:none!important}
header{padding:16px;text-align:center;background:radial-gradient(120% 90% at 50% 0%,#4a1a0a 0%,var(--bg) 70%)}
h1{font-family:Bungee,sans-serif;font-weight:400;font-size:clamp(20px,5vw,32px);margin:0}
main{max-width:900px;margin:0 auto;padding:0 14px 40px}
.login{max-width:340px;margin:40px auto;text-align:center}
input{width:100%;padding:14px;border-radius:14px;border:1px solid var(--line);background:#1d1512;color:var(--text);font:24px Fredoka,sans-serif;text-align:center;letter-spacing:6px}
button{font:inherit;cursor:pointer;border:0;border-radius:14px}
.big{width:100%;height:52px;margin-top:12px;background:linear-gradient(135deg,var(--fire),var(--fire2));color:#fff;font-weight:700;font-size:18px}
.tabs{display:flex;gap:8px;position:sticky;top:0;background:var(--bg);padding:10px 0;z-index:2}
.tabs button{flex:1;height:46px;background:#2c201b;color:var(--text);font-weight:700}
.tabs button.on{background:var(--fire);color:#120c0a}
.tabs b{display:inline-block;min-width:22px;padding:0 6px;border-radius:999px;background:var(--fire2);color:#fff;margin-left:6px;font-size:13px}
.order{background:var(--card);border:1px solid var(--line);border-radius:18px;padding:14px;margin:10px 0}
.order.new{border-color:var(--fire);box-shadow:0 0 18px rgba(255,120,30,.35)}
.top{display:flex;justify-content:space-between;gap:8px;font-weight:700}
.st{padding:2px 10px;border-radius:999px;background:#3a1d10;color:#ffb070;font-size:13px}
.items{font-size:18px;font-weight:700;margin:8px 0}
.muted{color:var(--muted);font-size:14px}
.acts{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}
.acts button{height:44px;padding:0 16px;background:linear-gradient(135deg,var(--fire),var(--fire2));color:#fff;font-weight:700}
.acts input{width:150px;font-size:16px;letter-spacing:0;padding:10px;text-align:left}
a{color:#ffb070}
.err{color:#ff7a6b}
.empty{text-align:center;color:var(--muted);padding:30px 0}
</style>
<header><h1>🔥 Restaurant 🔥</h1><p class="muted" style="margin:4px 0 0">Kitchen and rider screen · Burhanuddin BBQ</p></header>
<main>
 <div class="login" id="login">
  <p>Enter the restaurant PIN</p>
  <input id="pin" type="password" inputmode="numeric" maxlength="12" autocomplete="off">
  <button class="big" id="go">Open restaurant</button>
  <p class="err" id="lerr" hidden></p>
 </div>
 <div id="app" hidden>
  <div class="tabs"><button data-t="kitchen" class="on">Kitchen<b id="ck">0</b></button><button data-t="rider">Rider<b id="cr">0</b></button><button data-t="done">Done</button></div>
  <div id="list"></div>
  <p class="muted" id="sync" style="text-align:center"></p>
 </div>
</main>
<script>
var PIN='', orders=[], tab='kitchen', seen=null, timer=null;
var NEXT={'New':'Cooking','Cooking':'Ready','Ready':'On the way','On the way':'Delivered'};
var LABEL={'New':'Start cooking 🔥','Cooking':'Food is ready 🍱','Ready':'Rider picked up 🛵','On the way':'Delivered 🏠'};
function $(id){return document.getElementById(id);}
function el(t,c,x){var e=document.createElement(t);if(c)e.className=c;if(x!=null)e.textContent=x;return e;}
try{PIN=sessionStorage.getItem('kpin')||'';}catch(e){}
function beep(){try{var a=new (window.AudioContext||window.webkitAudioContext)();[0,0.25].forEach(function(t){var o=a.createOscillator(),g=a.createGain();o.frequency.value=880;g.gain.value=0.1;o.connect(g);g.connect(a.destination);o.start(a.currentTime+t);o.stop(a.currentTime+t+0.18);});}catch(e){}}
function load(first){
  google.script.run.withSuccessHandler(function(list){
    $('login').hidden=true; $('app').hidden=false;
    try{sessionStorage.setItem('kpin',PIN);}catch(e){}
    var ids=list.map(function(o){return o.key;});
    if(seen && list.some(function(o){return seen.indexOf(o.key)<0;})) beep();
    seen=ids; orders=list; draw();
    $('sync').textContent='Updated '+new Date().toLocaleTimeString()+' · checks for new orders every 10 seconds';
    clearTimeout(timer); timer=setTimeout(load,10000);
  }).withFailureHandler(function(err){
    if(String(err).indexOf('PIN')>=0){ $('app').hidden=true; $('login').hidden=false; $('lerr').textContent='Wrong PIN. Try again.'; $('lerr').hidden=false; try{sessionStorage.removeItem('kpin');}catch(e){} }
    else { $('sync').textContent='Could not reach the kitchen. Trying again…'; clearTimeout(timer); timer=setTimeout(load,15000); }
  }).getKitchen(PIN);
}
function inTab(o){ if(tab==='kitchen') return o.status==='New'||o.status==='Cooking'; if(tab==='rider') return o.status==='Ready'||o.status==='On the way'; return o.status==='Delivered'; }
function draw(){
  $('ck').textContent=orders.filter(function(o){return o.status==='New'||o.status==='Cooking';}).length;
  $('cr').textContent=orders.filter(function(o){return o.status==='Ready'||o.status==='On the way';}).length;
  var box=$('list'); box.textContent='';
  var mine=orders.filter(inTab);
  if(tab!=='done') mine.reverse();
  if(!mine.length){ box.appendChild(el('p','empty',tab==='kitchen'?'No orders to cook right now.':tab==='rider'?'Nothing to deliver right now.':'No delivered orders yet.')); return; }
  mine.forEach(function(o){
    var c=el('div','order'+(o.status==='New'?' new':''));
    var t=el('div','top'); t.appendChild(el('span',null,'Order '+o.num+' · '+o.customer)); t.appendChild(el('span','st',o.status)); c.appendChild(t);
    c.appendChild(el('div','items',o.items));
    c.appendChild(el('div','muted','Rs '+o.total+' · '+o.time));
    var a=el('div','muted','📍 '+o.address+(o.phone?' · 📞 ':'')); if(o.phone){var l=el('a',null,o.phone); l.href='tel:'+o.phone.replace(/[^0-9+]/g,''); a.appendChild(l);} c.appendChild(a);
    if(o.rider) c.appendChild(el('div','muted','Rider: '+o.rider));
    if(NEXT[o.status]){
      var acts=el('div','acts'), rin=null;
      if(o.status==='Ready'){ rin=el('input'); rin.placeholder='Rider name'; try{rin.value=localStorage.getItem('riderName')||'';}catch(e){} acts.appendChild(rin); }
      var b=el('button',null,LABEL[o.status]);
      b.onclick=function(){ b.disabled=true; b.textContent='Saving…'; var r=rin?rin.value.trim():o.rider; try{if(rin)localStorage.setItem('riderName',r);}catch(e){}
        google.script.run.withSuccessHandler(function(list){orders=list; seen=list.map(function(x){return x.key;}); draw();}).withFailureHandler(function(){b.disabled=false; b.textContent='Try again';}).setOrderStatus(PIN,o.id,o.token,NEXT[o.status],r); };
      acts.appendChild(b); c.appendChild(acts);
    }
    box.appendChild(c);
  });
}
document.querySelectorAll('.tabs button').forEach(function(b){ b.onclick=function(){ tab=b.getAttribute('data-t'); document.querySelectorAll('.tabs button').forEach(function(x){x.classList.toggle('on',x===b);}); draw(); }; });
$('go').onclick=function(){ PIN=$('pin').value.trim(); if(PIN) load(true); };
$('pin').addEventListener('keydown',function(e){ if(e.key==='Enter') $('go').click(); });
if(PIN) load(true);
</script>
`;
}
