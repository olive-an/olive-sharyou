/* おりーぶ庵 ― ホーム画面に入れたアプリの「通知」と「アイコンの数字（バッジ）」
   ・使えるのは、ホーム画面に追加したアイコンから開いたとき（iPhone/iPadは iOS 16.4 以降）。
   ・通知の許可は、本人がボタンを押したときだけ聞きます（勝手には聞きません）。
   ・アプリを開いたとき・画面にもどったときに、件数をアイコンの数字にします。
     数字はアプリを閉じても残ります。新しい期限が出たときと、その日はじめて開いたときに1回だけ通知します。
   ・アプリを開かなくても届くお知らせは、毎朝のメール（車両管理表のスクリプト）が受け持ちます。
   ・利用者・職員の名前は通知に出しません（ロック画面に出るため）。呼び出す側で件数だけの文にします。
   使い方：
     OliveNotify.update({app:'sharyou', title:'車両', url:'./', items:[{key:'…', text:'…'}]});
     el.innerHTML = OliveNotify.cardHtml('車両');  OliveNotify.bind(el, ()=>…再描画…);
*/
(function(){
  if(window.OliveNotify) return;
  const LS = 'oliveNotifyV1:';
  const isIOS = /iPad|iPhone|iPod/.test(navigator.userAgent) || (navigator.platform==='MacIntel' && navigator.maxTouchPoints>1);
  const standalone = () => !!(navigator.standalone || (window.matchMedia && matchMedia('(display-mode: standalone)').matches));
  const today = () => { const d=new Date(); return d.getFullYear()+'-'+(d.getMonth()+1)+'-'+d.getDate(); };
  const esc = s => String(s==null?'':s).replace(/[&<>"']/g, c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));

  function status(){
    if(!('Notification' in window)) return (isIOS && !standalone()) ? 'install' : 'none';
    if(isIOS && !standalone()) return 'install';
    return Notification.permission;           // 'default' | 'granted' | 'denied'
  }
  async function reg(){
    try{ if(navigator.serviceWorker) return await navigator.serviceWorker.getRegistration() || await navigator.serviceWorker.ready; }catch(e){}
    return null;
  }
  async function show(title, body, o){
    o = o||{}; const opt = {body, tag:o.tag||'olive', data:{url:o.url||location.href}};
    if(o.icon) opt.icon = o.icon;
    const r = await reg();
    try{ if(r && r.showNotification){ await r.showNotification(title, opt); return true; } }catch(e){}
    try{ new Notification(title, opt); return true; }catch(e){ return false; }
  }
  function setBadge(n){
    try{
      if(n>0 && navigator.setAppBadge) navigator.setAppBadge(n).catch(()=>{});
      else if(navigator.clearAppBadge) navigator.clearAppBadge().catch(()=>{});
    }catch(e){}
  }
  let last = null;
  async function update(o){
    last = o; const items = o.items||[];
    setBadge(items.length);
    if(status()!=='granted' || !items.length) { if(!items.length) try{ localStorage.removeItem(LS+o.app); }catch(e){} return; }
    let st={}; try{ st=JSON.parse(localStorage.getItem(LS+o.app)||'{}'); }catch(e){}
    const keys = items.map(x=>x.key), seen = st.keys||[];
    const fresh = keys.filter(k=>!seen.includes(k));
    if(st.day===today() && !fresh.length) return;        // 今日はもう知らせた・新しいものはない
    const list = (fresh.length && st.day===today()) ? items.filter(x=>fresh.includes(x.key)) : items;
    const body = list.slice(0,3).map(x=>'・'+x.text).join('\n') + (list.length>3?`\nほか${list.length-3}件`:'');
    const title = o.title+(fresh.length&&st.day===today()?'（新しいお知らせ）':`（${items.length}件）`);
    try{ localStorage.setItem(LS+o.app, JSON.stringify({day:today(), keys})); }catch(e){}   // 先に記録して、続けて呼ばれても2回出さない
    const ok = await show(title, body, {tag:'olive-'+o.app, url:o.url, icon:o.icon});
    if(!ok) try{ localStorage.setItem(LS+o.app, JSON.stringify(st)); }catch(e){}
  }
  async function ask(){
    if(!('Notification' in window)) return status();
    try{ await Notification.requestPermission(); }catch(e){}
    if(Notification.permission==='granted' && last){ try{ localStorage.removeItem(LS+last.app); }catch(e){} if(last.refresh) last.refresh(); else update(last); }
    return status();
  }
  function cardHtml(name){
    const s = status(), box = (inner, tone) => `<div class="oliveNt" style="margin-top:12px; padding:10px 12px; border:1px solid ${tone||'#d7dde4'}; border-radius:10px; background:#fff; font-size:13px; line-height:1.6">${inner}</div>`;
    if(s==='granted') return box(`🔔 <b>通知はオンです</b>　期限の件数がアイコンの数字に出ます。<button type="button" class="wpBtn" data-nt="test" style="margin-left:6px">ためしに通知</button>`);
    if(s==='default') return box(`🔔 <b>通知をオンにできます</b><br>期限が近いものの件数を、ホーム画面のアイコンに数字で出し、新しい期限が出たら通知します。<br><button type="button" class="wpBtn primary" data-nt="ask" style="margin-top:6px">通知をオンにする</button>`, '#123F75');
    if(s==='denied') return box(`🔕 <b>通知が止められています</b><br>${isIOS?`「設定」アプリ →「通知」→「${esc(name)}」→「通知を許可」をオンにしてください。`:'ブラウザのサイト設定で、このページの通知を「許可」にしてください。'}`);
    if(s==='install') return box(`📲 <b>ホーム画面に入れると、通知とアイコンの数字が使えます</b><br>Safariの共有ボタン（□に↑）→「ホーム画面に追加」→ 追加したアイコンから開いて、ここの「通知をオンにする」を押してください。`);
    return box(`この端末・ブラウザは通知に対応していません（iPhone・iPadは iOS 16.4 以降で使えます）。`);
  }
  function bind(root, after){
    if(!root) return;
    root.querySelectorAll('[data-nt="ask"]').forEach(b=>b.addEventListener('click', async ()=>{ const r=last&&last.refresh; await ask(); if(after && after!==r) after(); }));
    root.querySelectorAll('[data-nt="test"]').forEach(b=>b.addEventListener('click', async ()=>{
      const n = last ? (last.items||[]).length : 0;
      const ok = await show((last&&last.title)||'おりーぶ庵', n?`いま期限が近いものは ${n}件 です。`:'通知のテストです。いま知らせることはありません。', {tag:'olive-test', url:last&&last.url});
      if(!ok) alert('通知を出せませんでした。');
    }));
  }
  // 画面にもどったとき（ほかのアプリから切り替え）にも数字を更新
  document.addEventListener('visibilitychange', ()=>{ if(document.visibilityState==='visible' && last && last.refresh) try{ last.refresh(); }catch(e){} });
  window.OliveNotify = {status, ask, update, setBadge, show, cardHtml, bind};
})();
