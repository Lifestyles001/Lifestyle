// Paste your Google Sheet link inside the quotes (Share -> Anyone with the link -> Viewer).
// If left empty, the website reads products.xlsx from the same folder.
const SHEET_LINK = 'https://docs.google.com/spreadsheets/d/1Xky-DWZ3phPUPX-uw-yxEe-4ECUVE_DYoUE5fwSAjLs/edit?usp=drivesdk';
const EXCEL_FILE = 'products.xlsx';
// Paste your Google Apps Script web app link (the /exec link) here to reduce stock automatically when an order is placed.
const ORDER_API = 'https://script.google.com/macros/s/AKfycbz0HHRApLn3glsLGc90yoaG5nyUliZn5s3-tTUepxRNBvKysOdsXLoNEoJsS-u1KAl91A/exec';
const fixImg = u => { u = String(u||'').trim(); const m = u.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:export=\w+&)?id=)([\w-]+)/); return m ? 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w1200' : u; };
let S = {}, P = [], B = [], cat = 'All', cur = 0, timer, order = null;
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const isT = v => String(v ?? '').trim().toUpperCase() === 'T' || String(v ?? '').trim().toUpperCase() === 'TRUE';
const money = n => '₹' + Number(n).toLocaleString('en-IN');
const icons = {
  Instagram:'<svg viewBox="0 0 24 24" fill="none" stroke="#e1306c" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="5"/><circle cx="12" cy="12" r="4"/><circle cx="17.5" cy="6.5" r="1" fill="#e1306c"/></svg>',
  Facebook:'<svg viewBox="0 0 24 24" fill="#1877f2"><path d="M14 8V6.5c0-.8.2-1.2 1.3-1.2H17V2h-2.6C11.4 2 10 3.700 10 6.200V8H8v3.300h2V22h4V11.300h2.700L17 8z"/></svg>',
  YouTube:'<svg viewBox="0 0 24 24"><rect x="2" y="5" width="20" height="14" rx="4" fill="#ff0000"/><path d="M10 9l5 3-5 3z" fill="#fff"/></svg>'
};

const n0 = v => { const n = parseFloat(String(v ?? '').replace(/[^0-9.]/g, '')); return isNaN(n) ? 0 : n; };
const retN = p => (p && p.ret !== null) ? p.ret : retDays();
const retText = p => { const n = retN(p); return n === 0 ? 'No returns on this product' : n + ' days ' + (ORDER_API ? 'after delivery' : 'from the order date'); };
const dnTxt = () => '🚚 ' + (S.DeliveryNote || 'We deliver all over India.');
async function load(){
  try{
    let rows;
    const gm = SHEET_LINK.match(/docs\.google\.com\/spreadsheets\/d\/([\w-]+)/);
    if(gm){
      const data = {};
      const want = {Settings:[['Settings','Setting'], 'Key'], Products:[['Products','Product'], 'ProductID'], Banners:[['Banners','Banner'], 'Link']};
      await Promise.all(Object.keys(want).map(async n => {
        data[n] = [];
        for(const tab of want[n][0]){
          const t = await (await fetch(`https://docs.google.com/spreadsheets/d/${gm[1]}/gviz/tq?tqx=out:csv&sheet=${tab}&_=${Date.now()}`)).text();
          const w = XLSX.read(t, {type:'string'});
          const rr = XLSX.utils.sheet_to_json(w.Sheets[w.SheetNames[0]], {defval:''});
          if(rr.length && want[n][1] in rr[0]){ data[n] = rr; break; }
          if(!rr.length && String(t).includes(want[n][1])){ break; }
        }
      }));
      rows = n => data[n] || [];
    }else{
      const buf = await (await fetch((SHEET_LINK || EXCEL_FILE) + (SHEET_LINK ? '' : '?t=' + Date.now()))).arrayBuffer();
      const wb = XLSX.read(buf);
      rows = n => wb.Sheets[n] ? XLSX.utils.sheet_to_json(wb.Sheets[n], {defval:''}) : [];
    }
    rows('Settings').forEach(r => S[String(r.Key).trim()] = r.Value);
    P = rows('Products').filter(r => isT(r.Upload) && r.ProductID !== '').map(r => {
      const imgs = [1,2,3,4,5].map(i => fixImg(r['Image'+i])).filter(Boolean);
      const op = Number(r.OriginalPrice) || 0, sp = Number(r.SalePrice) || op;
      return {id:String(r.ProductID).trim(), name:r.Name, cat:String(r.Category).trim() || 'Other', desc:r.Description || r.Discription || '', imgs, op, sp,
        off: op > sp ? Math.round((op - sp) / op * 100) : 0,
        kw:[1,2,3,4,5].map(i => String(r['Search'+i]).toLowerCase().trim()).filter(Boolean),
        banner:isT(r.Banner),
        cod:n0(r.CODCharge), onl:n0(r.OnlineCharge),
        ret:(() => { const t = String(r.ReturnDays ?? '').trim(); if(t === '') return null; const n = parseInt(t); return isNaN(n) ? null : Math.max(0, n); })(),
        stock:(() => { const t = String(r.Quantity ?? '').trim(); if(t === '') return null; const n = parseInt(t); return isNaN(n) ? null : Math.max(0, n); })()};
    });
    P.reverse();   // newest product first
    B = [];
    P.filter(p => p.banner && p.imgs[0]).forEach(p => B.push({img:p.imgs[0], pid:p.id}));
    rows('Banners').filter(r => isT(r.Upload) && r.Image).forEach(r => B.push({img:fixImg(r.Image), link:String(r.Link).trim()}));
    init();
  }catch(e){
    $('grid').innerHTML = '<div class="empty">Could not load data. Please check the Google Sheet link and sharing (Anyone with the link), or open the website from its hosting address.</div>';
  }
}

function init(){
  $('dnote').textContent = dnTxt();
  if(S.StoreName){ $('store').textContent = S.StoreName; document.title = S.StoreName; }
  $('aboutTxt').textContent = S.AboutUs || '';
  if(!S.AboutUs) $('about').hidden = true;
  $('soc').innerHTML = ['Instagram','Facebook','YouTube'].filter(k => S[k]).map(k => `<a href="${esc(S[k])}" target="_blank" rel="noopener" title="${k}">${icons[k]}</a>`).join('');
  $('foot').textContent = S.StoreName ? '© ' + new Date().getFullYear() + ' ' + S.StoreName : '';
  const cs = ['All', ...new Set(P.map(p => p.cat))];
  $('cats').innerHTML = cs.map(c => `<div class="chip ${c===cat?'on':''}" onclick="setCat('${esc(c).replace(/'/g,"\\'")}')">${esc(c)}</div>`).join('');
  render(); banners();
}
function setCat(c){ cat = c; init(); }
$('q').addEventListener('input', render);
$('q').addEventListener('keydown', e => { if(e.key === 'Enter'){ e.preventDefault(); $('q').blur(); } });
$('q').addEventListener('search', () => $('q').blur());
['touchstart','scroll'].forEach(ev => window.addEventListener(ev, () => { if(document.activeElement === $('q')) $('q').blur(); }, {passive:true}));
function resetAll(){ $('q').value=''; $('q').blur(); cat='All'; init(); window.scrollTo(0,0); }

function render(){
  const q = $('q').value.toLowerCase().trim();
  $('backList').hidden = !(q || cat !== 'All');
  const list = P.filter(p => (cat==='All' || p.cat===cat) &&
    (!q || [p.name,p.id,p.cat,...p.kw].join(' ').toLowerCase().includes(q)));
  $('grid').innerHTML = list.length ? list.map(p => `
    <div class="card glass ${p.stock === 0 ? 'soldout' : ''}" data-id="${esc(p.id)}">
      ${p.off ? `<div class="off">${p.off}% OFF</div>` : ''}
      <div class="im"><img loading="lazy" src="${esc(p.imgs[0])}" alt="${esc(p.name)}">${p.stock === 0 ? '<div class="sold">Out of stock</div>' : ''}</div>
      <div class="in"><div class="nm">${esc(p.name)}</div><div class="cat">${esc(p.cat)} • ${esc(p.id)}</div>
      <div class="pr"><span class="sp">${money(p.sp)}</span>${p.off ? `<span class="op">${money(p.op)}</span>` : ''}</div>${p.stock !== null && p.stock > 0 && p.stock <= 5 ? `<div class="low">Only ${p.stock} left</div>` : ''}</div>
    </div>`).join('') : '<div class="empty">No watches found.</div>';
  document.querySelectorAll('.card').forEach(c => {
    c.onclick = () => openP(c.dataset.id);
    c.onmousemove = e => { const r = c.getBoundingClientRect(), x = (e.clientX-r.left)/r.width-.5, y = (e.clientY-r.top)/r.height-.5; c.style.transform = `rotateY(${x*14}deg) rotateX(${-y*14}deg) translateY(-6px)`; };
    c.onmouseleave = () => c.style.transform = '';
  });
}

function banners(){
  clearInterval(timer);
  $('banner').hidden = !B.length;
  if(!B.length) return;
  $('slides').innerHTML = B.map((b,i) => `<div class="slide" data-i="${i}"><img src="${esc(b.img)}" alt="Banner" draggable="false"></div>`).join('');
  $('dots').innerHTML = B.map((_,i) => `<i data-i="${i}"></i>`).join('');
  document.querySelectorAll('.slide').forEach(s => s.onclick = () => {
    if(moved) return;
    const i = +s.dataset.i;
    if(i !== cur) return show(i, true);
    const b = B[i]; if(b.pid) openP(b.pid); else if(b.link) window.open(b.link, '_blank', 'noopener');
  });
  document.querySelectorAll('.dots i').forEach(d => d.onclick = () => show(+d.dataset.i, true));
  show(0); autoplay();
}
function autoplay(){ clearInterval(timer); timer = setInterval(() => go(1, true), 3000); }
function show(i, reset){
  const n = B.length; cur = (i % n + n) % n;
  const h = Math.floor(n / 2);
  document.querySelectorAll('.slide').forEach((s,k) => {
    const d = ((k - cur + n + h) % n) - h;
    const a = Math.abs(d);
    s.style.zIndex = 10 - a;
    s.style.pointerEvents = a > 1 ? 'none' : 'auto';
    s.style.opacity = a > 1 ? 0 : (a ? .85 : 1);
    s.style.transform = a === 0 ? 'translateX(0) translateZ(0) rotateY(0)' : `translateX(${d*50}%) translateZ(-120px) rotateY(${-d*42}deg) scale(.82)`;
  });
  document.querySelectorAll('.dots i').forEach((s,k) => s.classList.toggle('on', k===cur));
  if(reset) autoplay();
}
function go(d, auto){ show(cur + d, !auto); }
let sx = null, moved = false;
const bn = $('banner');
bn.addEventListener('pointerdown', e => { sx = e.clientX; moved = false; });
bn.addEventListener('pointerup', e => {
  if(sx === null) return;
  const dx = e.clientX - sx; sx = null;
  if(Math.abs(dx) > 35){ moved = true; go(dx < 0 ? 1 : -1); setTimeout(() => moved = false, 350); }
});
bn.addEventListener('pointercancel', () => sx = null);

let depth = 0;
function push(v){ history.pushState({v}, ''); depth++; }
function openP(id){
  const p = P.find(x => x.id === id); if(!p) return;
  order = p; push('p'); viewP(p);
}
function viewP(p){
  $('modal').innerHTML = `<button class="backbtn" onclick="history.back()">← Back</button>
  <div class="md"><div><img class="main-img" id="mi" src="${esc(p.imgs[0])}"><div class="th">${p.imgs.map((s,i) => `<img class="${i?'':'on'}" src="${esc(s)}" onclick="mi.src=this.src;document.querySelectorAll('.th img').forEach(x=>x.classList.remove('on'));this.classList.add('on')">`).join('')}</div></div>
  <div><h2>${esc(p.name)}</h2><div class="cat">${esc(p.cat)} • ID: ${esc(p.id)}</div>
  <div class="pr"><span class="sp" style="font-size:1.6rem">${money(p.sp)}</span>${p.off ? `<span class="op">${money(p.op)}</span><b style="color:#ec4899">${p.off}% OFF</b>` : ''}</div>
  ${p.off ? `<div class="save">You save ${money(p.op - p.sp)}</div>` : ''}
  <div class="dt"><div><span>Product ID</span><b>${esc(p.id)}</b></div><div><span>Category</span><b>${esc(p.cat)}</b></div>${p.op ? `<div><span>MRP</span><b>${money(p.op)}</b></div>` : ''}<div><span>Sale Price</span><b>${money(p.sp)}</b></div><div><span>Cash on Delivery</span><b>${p.cod ? '+' + money(p.cod) + ' charge' : 'No extra charge'}</b></div><div><span>Online payment</span><b>${p.onl ? '+' + money(p.onl) + ' charge' : 'No extra charge'}</b></div><div><span>Return policy</span><b>${esc(retText(p))}</b></div><div><span>Availability</span><b>${p.stock === 0 ? 'Out of stock' : p.stock === null ? 'In stock' : p.stock + ' available'}</b></div>${p.off ? `<div><span>Discount</span><b>${p.off}% OFF</b></div>` : ''}</div>
  <h3 style="margin-top:14px">Details</h3><p style="margin-top:6px;line-height:1.6">${esc(p.desc)}</p>
  ${p.stock === 0 ? '<div class="bad">This product is currently out of stock.</div><button class="btn g" disabled style="opacity:.6">Out of Stock</button>' : (p.stock !== null && p.stock <= 5 ? `<div class="save" style="color:#c2410c">Hurry! Only ${p.stock} left.</div>` : '') + `<div class="dn">${esc(dnTxt())}</div><button class="btn" onclick="orderForm()">Order on WhatsApp</button>`}</div></div>`;
  $('ov').classList.add('on');
}
let ono = '';
const CS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
function chk(str){ let a = 17; for(let i = 0; i < str.length; i++) a += str.charCodeAt(i) * (i + 3); return CS[a % 32]; }
function genNo(){
  const d = new Date(), p2 = n => String(n).padStart(2, '0'), rnd = new Uint32Array(4); crypto.getRandomValues(rnd);
  const pre = String(S.OrderPrefix || 'OD').trim().toUpperCase().replace(/[^A-Z]/g, '').slice(0, 6) || 'OD';
  const dt = p2(d.getFullYear() % 100) + p2(d.getMonth() + 1) + p2(d.getDate()), rd = [...rnd].map(x => CS[x % 32]).join('');
  return pre + '-' + dt + '-' + rd + chk(pre + dt + rd);
}
const retDays = () => { const n = parseInt(S.ReturnDays); return n > 0 ? n : 7; };
const waNum = () => { let n = String(S.WhatsApp || '').replace(/\D/g, ''); if(n.length === 10) n = '91' + n; return n; };
const fmt = d => String(d.getDate()).padStart(2, '0') + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + d.getFullYear();
function parseNo(v){
  const m = String(v).toUpperCase().replace(/[^A-Z0-9]/g, '').match(/^([A-Z]{1,6})(\d{6})([A-Z2-9]{4})([A-Z2-9])$/);
  if(!m || chk(m[1] + m[2] + m[3]) !== m[4]) return null;
  const yy = +m[2].slice(0,2), mm = +m[2].slice(2,4), dd = +m[2].slice(4,6), d = new Date(2000 + yy, mm - 1, dd);
  if(d.getMonth() !== mm - 1 || d.getDate() !== dd) return null;
  const t = new Date(); t.setHours(0,0,0,0);
  const days = Math.round((t - d) / 864e5); if(days < 0) return null;
  return {no: m[1] + '-' + m[2] + '-' + m[3] + m[4], date: d, days};
}
function orderForm(){ if(order && order.stock === 0) return; loc = ''; ono = genNo(); push('f'); viewF(); }
const STATES = ['Andaman and Nicobar Islands','Andhra Pradesh','Arunachal Pradesh','Assam','Bihar','Chandigarh','Chhattisgarh','Dadra and Nagar Haveli and Daman and Diu','Delhi','Goa','Gujarat','Haryana','Himachal Pradesh','Jammu and Kashmir','Jharkhand','Karnataka','Kerala','Ladakh','Lakshadweep','Madhya Pradesh','Maharashtra','Manipur','Meghalaya','Mizoram','Nagaland','Odisha','Puducherry','Punjab','Rajasthan','Sikkim','Tamil Nadu','Telangana','Tripura','Uttar Pradesh','Uttarakhand','West Bengal'];
const maxQty = p => p.stock === null ? 20 : p.stock;
function viewF(){
  const p = order;
  $('modal').innerHTML = `<button class="backbtn" onclick="history.back()">← Back</button><h2>Order Details</h2>
  <div class="tag">Order No: <b>${esc(ono)}</b></div>
  <div class="tag">${esc(p.name)} (${esc(p.id)}) — ${money(p.sp)} each</div>
  <div class="dn">${esc(dnTxt())}</div>
  <label class="hl">Your name *</label><input id="fn" autocomplete="name">
  <label class="hl">Mobile number *</label><input id="fp" type="tel" inputmode="numeric" maxlength="10" autocomplete="tel">
  <label class="hl">Full address (house no., street, landmark) *</label><textarea id="fa" rows="3"></textarea>
  <label class="hl">City *</label><input id="fci" autocomplete="address-level2">
  <label class="hl">State *</label><select id="fst"><option value="">Select state</option>${STATES.map(x => `<option>${x}</option>`).join('')}</select>
  <label class="hl">Pincode *</label><input id="fc" type="tel" inputmode="numeric" maxlength="6" autocomplete="postal-code">
  <label class="hl">Quantity (how many pieces do you want to buy?)</label>
  <div class="qty"><button type="button" onclick="qStep(-1)">−</button><input id="fq" type="number" inputmode="numeric" min="1" max="${maxQty(p)}" value="1" oninput="qInfo()" onchange="qChk()"><button type="button" onclick="qStep(1)">+</button></div>
  <div class="tag" id="qinfo"></div>
  <label class="hl">How would you like to pay? *</label>
  <label class="rad"><input type="radio" name="pm" value="COD" onchange="qInfo()"> Cash on Delivery ${p.cod ? '(+' + money(p.cod) + ' charge)' : '(no extra charge)'}</label>
  <label class="rad"><input type="radio" name="pm" value="Online" onchange="qInfo()"> Online payment ${p.onl ? '(+' + money(p.onl) + ' charge)' : '(no extra charge)'}</label>
  <div class="tag">Online payment: we will share the payment details with you on WhatsApp. If the payment is not received, the order is cancelled automatically.</div>
  <button class="btn g" onclick="geo(this)">📍 Add my current location (optional)</button>
  <div class="err" id="gerr"></div>
  <button class="btn" id="sendb" onclick="send()">Send Order on WhatsApp</button>`;
  qChk();
}
function qVal(){ const m = maxQty(order); let v = parseInt($('fq').value); if(!(v >= 1)) v = 1; if(v > m) v = m; return v; }
const payM = () => { const e = document.querySelector('input[name=pm]:checked'); return e ? e.value : ''; };
const chargeFor = (p, m) => m === 'Online' ? p.onl : m === 'COD' ? p.cod : 0;
function qInfo(){
  const p = order, raw = parseInt($('fq').value) || 0, m = maxQty(p), q = Math.max(Math.min(raw, m), 0), pm = payM(), ch = chargeFor(p, pm);
  $('qinfo').innerHTML = (p.stock !== null ? `Available: <b>${p.stock}</b> • ` : '') + `Items: <b>${money(p.sp * q)}</b>` +
    (pm ? ` • ${pm === 'COD' ? 'COD' : 'Online'} charge: <b>${money(ch)}</b> • Payable: <b>${money(p.sp * q + ch)}</b>` : '') + (raw > m ? ` <span style="color:#dc2626">• Only ${m} available</span>` : '');
}
function qChk(){ $('fq').value = qVal(); qInfo(); }
function qStep(d){ const m = maxQty(order), v = qVal(); $('fq').value = v + d; qChk(); if(d > 0 && v >= m) $('qinfo').innerHTML += ' <span style="color:#dc2626">• Maximum quantity reached</span>'; }
let loc = '';
function geo(b){
  const ge = $('gerr'); ge.textContent = ''; loc = '';
  if(!navigator.geolocation) return alert('Location is not supported on this phone or browser.');
  b.textContent = '📍 Finding your location...';
  navigator.geolocation.getCurrentPosition(pos => {
    loc = `https://maps.google.com/?q=${pos.coords.latitude},${pos.coords.longitude}`;
    b.textContent = '✅ Location added';
  }, () => { b.textContent = '📍 Add my current location (optional)'; ge.textContent = 'Location access was denied. You can still place the order without it.'; }, {enableHighAccuracy:true, timeout:15000});
}
async function send(){
  const g = id => $(id).value.trim(), p = order;
  const name = g('fn'), mob = g('fp').replace(/\D/g, ''), addr = g('fa'), city = g('fci'), st = $('fst').value, pin = g('fc');
  if(!name || !mob || !addr || !city || !st || !pin) return alert('Please fill in all fields marked with *.');
  if(!/^[6-9]\d{9}$/.test(mob)) return alert('Please enter a valid 10-digit mobile number.');
  if(!/^[1-9]\d{5}$/.test(pin)) return alert('Please enter a valid 6-digit pincode.');
  const pm = payM(); if(!pm) return alert('Please choose a payment method (Cash on Delivery or Online payment).');
  const num = waNum(); if(!num) return alert('The store WhatsApp number is not set.');
  const qty = qVal(), ch = chargeFor(p, pm), pay = p.sp * qty + ch;
  if(p.stock !== null && qty > p.stock) return alert('Only ' + p.stock + ' in stock.');
  const btn = $('sendb'), label = btn.textContent; btn.disabled = true; btn.textContent = 'Placing your order...';
  const fail = m => { alert(m); btn.disabled = false; btn.textContent = label; };
  if(ORDER_API){
    try{
      const j = await (await fetch(ORDER_API, {method:'POST', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify({action:'order', orderNo:ono, productId:p.id, qty, method:pm})})).json();
      if(!j.ok){
        if(typeof j.left === 'number'){ p.stock = j.left; render(); }
        fail(j.error || 'Could not place the order.');
        if(p.stock === 0) closeM(); else qChk();
        return;
      }
      if(typeof j.left === 'number'){ p.stock = j.left; render(); }
    }catch(e){ return fail('Could not place the order right now. Please check your internet connection and try again.'); }
  }else if(p.stock !== null){ p.stock = Math.max(0, p.stock - qty); render(); }
  const url = location.href.split('#')[0];
  const msg = `*New Order*\n*Order No:* ${ono}\n\n*Product:* ${p.name}\n*Product ID:* ${p.id}\n*Category:* ${p.cat}\n*Price (each):* ${money(p.sp)}${p.off ? ` (MRP ${money(p.op)}, ${p.off}% off)` : ''}\n*Quantity:* ${qty}\n*Items total:* ${money(p.sp * qty)}\n*Payment method:* ${pm === 'COD' ? 'Cash on Delivery' : 'Online payment'}\n*Extra charge:* ${money(ch)}\n*Amount payable:* ${money(pay)}\n*Image:* ${new URL(p.imgs[0], url).href}\n\n*Customer:* ${name}\n*Mobile:* ${mob}\n*Address:* ${addr}\n*City:* ${city}\n*State:* ${st}\n*Pincode:* ${pin}${loc ? `\n*Location:* ${loc}` : ''}\n\n_To cancel or return, enter this Order No. in Order Help on the website. Return policy: ${retText(p)}._`;
  const wa = `https://wa.me/${num}?text=${encodeURIComponent(msg)}`;
  viewOK(ono, wa, pm, pay);
  window.open(wa, '_blank');
}
function viewOK(no, wa, pm, pay){
  $('modal').innerHTML = `<h2>Almost done ✅</h2>
  <div class="good" style="font-size:1rem;text-align:center">Your Order No.<br><b style="font-size:1.4rem;letter-spacing:1px">${esc(no)}</b></div>
  <a class="btn" style="text-align:center;text-decoration:none" href="${esc(wa)}" target="_blank" rel="noopener">Open WhatsApp and send your order</a>
  <div class="dn" style="margin-top:12px">${pm === 'Online' ? 'Online payment: the store will share the payment details with you on WhatsApp. Amount: ' + money(pay) + '. If the payment is not received, your order will be cancelled.' : 'Cash on Delivery: please keep ' + money(pay) + ' ready to pay when the product is delivered.'}</div>
  <p style="margin-top:12px;line-height:1.6"><b>Important:</b> your order is placed only after you send the message on WhatsApp. If WhatsApp did not open, tap the green button above.</p>
  <button class="btn g" onclick="navigator.clipboard && navigator.clipboard.writeText('${esc(no)}'); this.textContent='Copied ✅'">Copy Order No.</button>
  <p style="margin-top:14px;line-height:1.6">Please keep this number safe. You will need it for a cancel or return request under <b>Order Help</b> on the website. Return policy: <b>${esc(retText(order))}</b>.${S.ReturnPolicy ? ' ' + esc(S.ReturnPolicy) : ''}</p>
  <button class="btn" onclick="closeM()">OK</button>`;
}
function openH(){ push('h'); viewH(); }
function viewH(){
  $('modal').innerHTML = `<button class="backbtn" onclick="history.back()">← Back</button><h2>Order Cancel / Return</h2>
  <div class="dn" style="background:rgba(224,231,255,.9);color:#3730a3">${ORDER_API ? 'Each product has its own return period. It starts on the day your order is delivered to you.' : 'Return policy: within ' + retDays() + ' days of the order.'}${S.ReturnPolicy ? ' ' + esc(S.ReturnPolicy) : ''}</div>
  <label class="hl">Order No. (for example OD-261221-3CPPK)</label><input id="hno" autocapitalize="characters" placeholder="Enter Order No.">
  <label class="hl">What would you like to do?</label><select id="hty" onchange="$('hres').innerHTML=''"><option>Return</option><option>Cancel</option></select>
  <button class="btn" onclick="hCheck()">Check</button><div id="hres"></div>`;
  $('ov').classList.add('on');
}
async function hCheck(){
  const o = parseNo($('hno').value), ty = $('hty').value, res = $('hres');
  if(!o){ res.innerHTML = '<div class="bad">Invalid Order No. Please check the full number in your order message on WhatsApp and try again.</div>'; return; }
  if(ORDER_API){
    res.innerHTML = '<div class="tag">Checking your order...</div>';
    try{
      const j = await (await fetch(ORDER_API, {method:'POST', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify({action:'checkOrder', orderNo:o.no, type:ty})})).json();
      if(!j.ok){ res.innerHTML = `<div class="bad">${j.expired ? '❌ ' : ''}${esc(j.error)}</div>`; return; }
      return hForm(o, ty, j.message);
    }catch(e){ res.innerHTML = '<div class="bad">Could not check your order right now. Please try again.</div>'; return; }
  }
  const n = retDays();
  if(o.days > n){
    res.innerHTML = `<div class="bad">❌ Your return policy has expired.<br>This order was placed on ${fmt(o.date)}. A ${ty === 'Return' ? 'return' : 'cancellation or return'} is allowed only within ${n} days of the order, and ${o.days} days have passed.</div>`; return;
  }
  hForm(o, ty, `Order ${o.no} (${fmt(o.date)}). You are eligible for ${ty === 'Return' ? 'a return (' + (n - o.days) + ' days left)' : 'a cancellation'}.`);
}
function hForm(o, ty, msg){
  $('hres').innerHTML = `<div class="good">✅ ${esc(msg)}</div>
  <label class="hl">Your name</label><input id="hn"><label class="hl">Mobile number</label><input id="hp" type="tel">
  <label class="hl">Reason (why do you want to ${ty === 'Return' ? 'return' : 'cancel'}?)</label><textarea id="hrs" rows="3"></textarea>
  <button class="btn" onclick="hSend('${esc(o.no)}')">Send ${ty} request on WhatsApp</button>`;
}
async function hSend(no){
  const o = parseNo(no), ty = $('hty').value, g = id => $(id).value.trim();
  if(!o) return alert('There is a problem with the Order No.');
  if(!g('hn') || !g('hp') || !g('hrs')) return alert('Name, mobile and reason are required.');
  const num = waNum(); if(!num) return alert('The store WhatsApp number is not set.');
  if(!ORDER_API && o.days > retDays()) return alert('Your return policy has expired.');
  const btn = document.querySelector('#hres .btn'); btn.disabled = true; btn.textContent = 'Please wait...';
  if(ORDER_API){
    try{
      const j = await (await fetch(ORDER_API, {method:'POST', headers:{'Content-Type':'text/plain;charset=utf-8'}, body:JSON.stringify({action:'submitRequest', orderNo:o.no, type:ty})})).json();
      if(!j.ok){ $('hres').innerHTML = `<div class="bad">${j.expired ? '❌ ' : ''}${esc(j.error)}</div>`; return; }
    }catch(e){ alert('Could not send your request right now. Please try again.'); btn.disabled = false; btn.textContent = 'Send ' + ty + ' request on WhatsApp'; return; }
  }
  const msg = `*${ty} Request*\n*Order No:* ${o.no}\n\n*Name:* ${g('hn')}\n*Mobile:* ${g('hp')}\n*Reason:* ${g('hrs')}`;
  const wa = `https://wa.me/${num}?text=${encodeURIComponent(msg)}`;
  $('hres').innerHTML = `<div class="good">✅ Your ${ty.toLowerCase()} request has been recorded for Order ${esc(o.no)}.</div>
  <a class="btn" style="text-align:center;text-decoration:none" href="${esc(wa)}" target="_blank" rel="noopener">Open WhatsApp and send your request</a>
  <p style="margin-top:10px;line-height:1.6">The store receives your request only after you send the message on WhatsApp.</p>`;
  window.open(wa, '_blank');
}
function closeM(){ if(depth > 0) history.go(-depth); else $('ov').classList.remove('on'); }
window.addEventListener('popstate', e => {
  const v = e.state && e.state.v;
  if(v === 'f'){ depth = 2; viewF(); }
  else if(v === 'h'){ depth = 1; viewH(); }
  else if(v === 'p' && order){ depth = 1; viewP(order); $('ov').classList.add('on'); }
  else { depth = 0; $('ov').classList.remove('on'); document.activeElement && document.activeElement.blur(); }
});
$('ov').addEventListener('click', e => { if(e.target === $('ov')) closeM(); });
load();
