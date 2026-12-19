// ==UserScript==
// @name         AjourCare Mobil · Læsevisning
// @namespace    dk.ajourcare.mobil.local
// @version      0.2.0
// @description  Valgfri læsevisning af synlige rækker på Ledige vagter og Book vagt.
// @match        https://ajourcare.temponizer.dk/index.php?page=freevagter*
// @match        https://ajourcare.temponizer.dk/?page=freevagter*
// @match        https://ajourcare.temponizer.dk/index.php?page=findvikar&*
// @match        https://ajourcare.temponizer.dk/?page=findvikar&*
// @match        https://ajourcare.temponizer.dk/index.php?vagt_avail_id=*&page=findvikar*
// @match        https://ajourcare.temponizer.dk/?vagt_avail_id=*&page=findvikar*
// @grant        none
// @run-at       document-idle
// @noframes
// @updateURL    none
// @downloadURL  none
// ==/UserScript==
(() => {
'use strict';
function mount(source) {
  if (!document.body || document.querySelector('ac-mobil-pilot') || !window.HTMLDialogElement) return;
  const demo=Boolean(source.demo);
  const el=(tag,cls='',text='')=>{
    const node=document.createElement(tag);
    if(cls) node.className=cls;
    if(text) node.textContent=text;
    return node;
  };
  const button=(name,fn,cls='')=>{
    const btn=el('button',cls,name);
    btn.type='button';
    btn.addEventListener('click',fn);
    return btn;
  };
  const icon=id=>{
    const paths={
      heart:'M12 21 L3.7 12.5 C-2 6.4 6 0 12 6.7 C18 0 26 6.4 20.3 12.5 Z M3 11.5 H8 L10 8 L13 15 L15 11.5 H21',
      calendar:'M5 5 H19 Q21 5 21 7 V19 Q21 21 19 21 H5 Q3 21 3 19 V7 Q3 5 5 5 Z M7 3 V7 M17 3 V7 M3 10 H21 M8 15 H10 M14 15 H16',
      chat:'M21 11 Q21 19 12 19 Q10 19 8 18 L3 21 L4 15 Q2.5 13 3 10 Q4 3 12 3 Q21 3 21 11 Z M8 9 H16 M8 13 H13',
      arrow:'M9 6 L15 12 L9 18',back:'M10 5 L3 12 L10 19 M3 12 H21',
      search:'M18 10 A7.5 7.5 0 1 1 3 10 A7.5 7.5 0 1 1 18 10 M16 16 L21 21',
      person:'M16 7 A4 4 0 1 1 8 7 A4 4 0 1 1 16 7 M4 21 Q4 14 12 14 Q20 14 20 21'
    };
    const ns='http://www.w3.org/2000/svg';
    const svg=document.createElementNS(ns,'svg'), path=document.createElementNS(ns,'path');
    svg.setAttribute('viewBox','0 0 24 24');
    svg.setAttribute('aria-hidden','true');
    path.setAttribute('d',paths[id]);
    svg.append(path);
    return svg;
  };
  const host=el('ac-mobil-pilot');
  const root=host.attachShadow({mode:'open'});
  const dialog=el('dialog');
  dialog.setAttribute('aria-label',demo?'AjourCare mobil, fiktive data':'Mobilvisning af Temponizer');
  const launcher=button(demo?'Åbn demo':'Mobilvisning',open,'launch');
  const style=el('style','',css);
  root.append(style,launcher,dialog);
  for(const name of ['keydown','keyup','keypress','input','change','click','pointerdown','pointerup','submit']) {
    root.addEventListener(name,e=>e.stopPropagation());
  }
  document.body.append(host);
  const workers=!!source.finding;
  let filter='Alle', query='', snapshot, main, title, offset=0;
  let features;
  function reset(){
    offset=0;
    filter='Alle';
    query='';
    snapshot=source.read();
  }
  function scale(){
    const mobile=matchMedia('(pointer:coarse)').matches;
    const factor=mobile && screen.width && innerWidth>screen.width*1.35 ? innerWidth/screen.width : 1;
    host.style.setProperty('--mag',String(factor));
    if(mobile){
      host.style.setProperty('--frameWidth',innerWidth+'px');
      host.style.setProperty('--frameHeight',innerHeight+'px');
    }
  }
  function open(){
    if (dialog.open) return;
    scale();
    reset();
    dialog.showModal();
    list();
  }
  function close(){
    if(dialog.open) dialog.close();
    dialog.replaceChildren();
    snapshot=null; main=null; title=null; query=''; offset=0;
  }
  function screenView(heading,back,active='Vagter') {
    const head=el('header');
    const strip=el('div','flex');
    if(back) {
      const prev=button('Tilbage',back,'plain');
      prev.prepend(icon('back'));
      strip.append(prev);
    } else {
      const brand=el('div','brand','Ajour');
      brand.append(el('span','','Care'));
      brand.prepend(icon('heart'));
      strip.append(brand);
    }
    strip.append(el('span','flag',demo?'Fiktive data':'Læsevisning'),
      demo ? button('Nulstil demo',()=>{source.reset(); reset(); list('Demoen er nulstillet.')},'plain small') : button('Luk',close,'plain'));
    title=el('h1','',heading);
    title.tabIndex=-1;
    head.append(strip,title);
    main=el('main');
    dialog.replaceChildren(head,main);
    if(demo){
      const nav=el('nav');
      for(const [name,path,go] of [['Vagter','calendar',()=>list()],['Beskeder','chat',()=>features.inbox()]]){
        const tab=button(name,go,'tab');
        tab.prepend(icon(path));
        if(name===active) tab.setAttribute('aria-current','page');
        nav.append(tab);
      }
      dialog.append(nav);
    }
    title.focus({preventScroll:true});
    return main;
  }
  const interestText=n=>n===null?'Interesse ukendt':n===1?'1 interesseret':n+' interesserede';
  function card(s) {
    const line=el('span','card');
    if(workers) {
      line.append(el('strong','customer',s.name),el('span','meta',[s.title,s.km,s.calendar].filter(Boolean).join(' · ')));
      if(s.note)line.append(el('span','warn',s.note));
      return line;
    }
    const group=s.kind==='multi';
    const top=el('span','between');
    top.append(el('span','date',s.date),el('span','badge'+(s.count>0?' yes':''),interestText(s.count)));
    const time=el('strong','time',s.time);
    if(group) time.append(el('span','group','Multivagt'));
    line.append(top,time,el('span','customer',s.customer),
      el('span','meta',s.role+(s.order?'  ·  '+(group?s.order:'Nr. '+s.order):'')));
    return line;
  }
  const alert=t=>{
    const n=el('div','note',t);
    n.setAttribute('role','status');
    return n;
  };
  function handoff(fn) {
    dialog.close();
    if(fn()){close();return}
    dialog.showModal();
    const error=screenView('Listen er ændret');
    snapshot=null;
    error.append(alert('Rækken eller siden er ændret. Vælg igen fra den aktuelle liste.'),button('Læs listen igen',reread,'primary'));
  }
  function details(s) {
    const area=screenView(workers?'Vikar':demo?'Find vikar':'Vagtdetaljer',()=>list('',s.key));
    area.append(card(s));
    if(demo) return features.candidates(s,area);
    if(workers && snapshot.job)jobInfo(snapshot.job,area);
    if(s.link){
      area.append(button('Se vikarer',()=>handoff(()=>source.openWorkers(s)),'primary'),
        el('p','muted','Åbner Book vagt. Tryk på Mobilvisning igen for at se vikarerne i den valgte kategori.'));
    }
    if(!s.link)area.append(el('p','muted',workers?
      'Find den markerede vikar på Book vagt. Kontrollér navn, nummer og vagt, før du kontakter eller booker vikaren i Temponizer.':
      s.kind==='multi'?'Vælg den enkelte vagt i gruppen i Temponizer. Gruppens størrelse er ukendt.':
      'Åbn Book vagt på den markerede række i Temponizer for at finde eller kontakte en vikar.'));
    area.append(button('Vis i Temponizer',()=>handoff(()=>source.mark(s)),s.link?'secondary':'primary'));
  }
  function reread() {reset();list()}
  function jobInfo(job,area){
    area.append(el('strong','customer',job.customer),el('div','context',job.date+' · '+job.time+' · '+job.role));
    const info=el('details','fold'),dl=el('dl');
    for(const [name,value] of [['Bestillingsnr.',job.order],...job.extra])dl.append(el('dt','',name),el('dd','',value));
    info.append(el('summary','','Vagtinfo'),dl);
    const group=el('div','between');
    group.append(el('div','context',job.category),
      button('Vis kategorier',()=>handoff(()=>source.showCategories(job)),'link'));
    area.append(info,group);
  }
  function list(message='',key=''){
    const {items,partial}=snapshot;
    const area=screenView(workers?'Find vikar':'Ledige vagter');
    if(message) area.append(alert(message));
    if(!demo){
      const info=el('div','between info');
      info.append(el('span','','Kun synlige rækker på siden'),button('Læs listen igen',reread,'link'));
      area.append(info);
    }
    if(snapshot.job)jobInfo(snapshot.job,area);
    if(!items.length){
      if(snapshot.job && !partial && snapshot.job.category.endsWith('(0)')){
        area.append(alert('Den valgte kategori viser 0. Tryk på Vis kategorier, vælg en anden fane i Temponizer og tryk på Mobilvisning igen.'));
        return;
      }
      area.append(alert(demo?'Alle demovagter er behandlet.':'Listen kan ikke aflæses sikkert. Luk visningen og kontrollér filtre og indlæsning i Temponizer.'));
      return;
    }
    if(partial) area.append(alert('Dele af listen kunne ikke læses. Kontrollér originalen.'));
    const bar=el('label','search');
    const input=el('input');
    input.type='search';
    input.autocomplete='off';
    input.placeholder=workers?'Søg på navn, titel eller vigtig info':'Søg på kunde, dato, fag eller nr.';
    input.setAttribute('aria-label',input.placeholder);
    input.value=query;
    bar.append(icon('search'),input);
    const filters=el('div','filters');
    const result=el('div','result');
    const count=el('div','caption');
    count.setAttribute('role','status');
    function show(){
      const term=query.trim().toLocaleLowerCase('da');
      const matches=items.filter(s=>{
        if(filter==='Med interesse' && !(s.count>0)) return false;
        if(filter==='Multivagter' && s.kind!=='multi') return false;
        const text=workers?[s.name,s.title,s.note]:[s.date,s.time,s.role,s.customer,s.order];
        return text.join(' ').toLocaleLowerCase('da').includes(term);
      });
      const multi=matches.filter(s=>s.kind==='multi').length;
      const single=matches.length-multi;
      count.textContent=workers?(matches.length===1?'1 vist vikar':matches.length+' viste vikarer'):
        single+' enkeltvagt'+(single===1?'':'er')+'  ·  '+multi+' multivagt'+(multi===1?'':'er');
      if(!demo && filter==='Med interesse'){
        const unknown=items.filter(s=>s.count===null && [s.date,s.time,s.role,s.customer,s.order].join(' ').toLocaleLowerCase('da').includes(term)).length;
        if(unknown)count.textContent=matches.length+' med bekræftet interesse · '+unknown+' med ukendt interessetal';
      }
      for(const b of filters.children) b.setAttribute('aria-pressed',String(filter===b.textContent));
      result.replaceChildren();
      if(!matches.length){
        result.append(alert('Ingen viste rækker passer til din søgning.'),button('Ryd søgning og filtre',()=>{query='';filter='Alle';list()},'secondary'));
      }
      for(const s of matches){
        const btn=button('',()=>{offset=area.scrollTop;details(s)},'row');
        btn.append(card(s),icon('arrow'));
        if(s.key===key) btn.dataset.selected='true';
        result.append(btn);
      }
    }
    input.addEventListener('input',()=>{query=input.value;show()});
    if(!workers) for(const name of ['Alle','Med interesse','Multivagter']){
      filters.append(button(name,()=>{filter=name;show()}));
    }
    area.append(bar,filters,count,result);
    show();
    if(key) {
      area.scrollTop=offset;
      result.querySelector('[data-selected]')?.focus({preventScroll:true});
    }
  }
  if(demo) features=source.demo({el,button,icon,screenView,details,card,alert,reset,list});
  dialog.addEventListener('cancel',e=>{e.preventDefault(); if(!demo) close();else list()});
  if(!demo) {
    document.addEventListener('visibilitychange',()=>{if(document.hidden)close()});
    window.addEventListener('pagehide',close);
  }
  window.addEventListener('resize',scale);
  scale();
  if(demo) open();
}
const css=":host {\n  all: initial; --ink: #122e45; --navy:#102e48; --paper:#f0f4f7; --muted:#506479;\n  --line:#d5dfe6; --accent:#00665f; --green:#d8f3eb; --red:#ff8286;\n  color-scheme:light; font:16px/1.4 -apple-system,BlinkMacSystemFont,\"Segoe UI\",sans-serif;\n  color:var(--ink); text-align:left; direction:ltr;\n}\n*, *::before,*::after {box-sizing:border-box}\nbutton,input,textarea {font:inherit;color:inherit; border:0; border-radius:0; margin:0; padding:0;background:none}\nbutton {cursor:pointer;touch-action:manipulation;min-height:44px;font-weight:650}\nbutton:active {filter:brightness(.93)}\nbutton:disabled {background:#d9e3e7;color:#485d6d;cursor:default}\nbutton:focus-visible, input:focus-visible, textarea:focus-visible {outline:3px solid #2281c8; outline-offset:2px}\nheader button:focus-visible {outline-color:#fff;outline-offset:-3px}\nsvg {width:21px;height:21px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex:none}\n.launch {position:fixed;left:12px;bottom:calc(12px + env(safe-area-inset-bottom));z-index:2147483645;\n  background:var(--navy);color:white;padding:10px 16px;border:2px solid white;box-shadow:0 2px 6px #102e4826;border-radius:12px;zoom:var(--mag,1)}\n:host(:has(dialog[open])) .launch {display:none}\ndialog {padding:0;border:0;position:fixed;inset:0;margin:auto;max-height:none;max-width:none;overflow:hidden;\n  width:min(calc(var(--frameWidth,100vw) / var(--mag,1)),540px);height:min(calc(100vh / var(--mag,1)),960px);height:min(calc(var(--frameHeight,100dvh) / var(--mag,1)),960px);\n  color:var(--ink);background:var(--paper);zoom:var(--mag,1);font:inherit;overscroll-behavior:contain}\ndialog[open] {display:flex;flex-direction:column}\ndialog::backdrop {background:#102e4861}\nheader {flex:none;background:var(--navy);color:white;padding:calc(6px + env(safe-area-inset-top)) 16px 16px}\n.flex,.brand,.between,.plain,.search,.row,.person,.thread,nav,.tab,.filters,.time {display:flex;align-items:center}\n.flex {gap:8px;justify-content:space-between}\n.brand {font-size:19px;font-weight:750;letter-spacing:-.7px}\n.brand svg {color:var(--red);margin-right:6px;width:25px;height:25px}\n.brand span {color:#b4e8dd}\n.flag {font-size:12px;color:#c5f6ea;font-weight:600;white-space:nowrap;margin-right:auto}\n.plain {gap:5px;font-size:15px;justify-content:center;min-width:44px}\n.small {font-size:13px;font-weight:550;color:#e3eaf0}\nh1 {font-size:28px;line-height:1.16;letter-spacing:-.7px;outline:none;margin:5px 0 0;overflow-wrap:anywhere}\nh2 {font-size:20px;letter-spacing:-.4px;margin:20px 0 10px}\nmain {padding:16px 14px calc(18px + env(safe-area-inset-bottom));overflow-y:auto;overscroll-behavior:contain;flex:1;min-height:0;overflow-wrap:anywhere}\nmain:has(+nav) {padding-bottom:18px}\n.between {justify-content:space-between;gap:6px;flex-wrap:wrap}\n.info {margin:-8px 0 6px;font-size:13px;color:var(--muted)}\n.search,.lookup,textarea {width:100%;background:#fff;border:1px solid #c2d0db;border-radius:10px;padding:0 12px;min-height:46px}\n.search {gap:8px;color:var(--muted)}\n.search input {width:100%;min-width:0;color:var(--ink);height:44px}\n.search input:focus {outline:0}\n.search:focus-within {outline:2px solid #2281c8;outline-offset:1px}\n::placeholder {color:#5d7180;opacity:1}\n.filters {display:grid;grid-template-columns: .65fr 1.3fr 1.15fr;padding:3px;margin:12px 0 0;background:#dfe7ed;border-radius:10px}\n.filters:empty {display:none}\n.filters button {font-size:14px;font-weight:600;color:#445969;padding:0 3px;border-radius:8px}\n.filters button[aria-pressed=true] {background:white;color:var(--ink);box-shadow:0 1px 3px #102e4822}\n.caption {color:var(--muted);font-size:14px;font-weight:600;margin:14px 2px 10px}\n.row,.person,.thread,main>.card {background:white;width:100%;border:1px solid var(--line);border-radius:12px;text-align:left;padding:14px;margin:0 0 10px;gap:8px;font-weight:400}\n.row>svg,.person>svg,.thread>svg {margin-left:auto;color:#63788b;width:18px}\n.card,.lines {min-width:0;display:block;flex:1}\n.time {font-size:22px;gap:8px;line-height:1.2;font-weight:700;letter-spacing:-.5px;margin:5px 0 8px;flex-wrap:wrap;font-variant-numeric:tabular-nums}\n.customer,.meta {display:block}\n.customer {font-weight:650;font-size:16px}\n.date {font-size:14px;color:#40586b;font-weight:600}\n.meta {color:var(--muted);font-size:14px;line-height:1.4;margin-top:3px}\n.badge,.group {font-weight:650;font-size:12px;letter-spacing:0;padding:4px 8px;border-radius:6px;background:#ecf0f3;color:#4a6070}\n.yes {background:var(--green);color:#00604f}\n.group {background:#fff1ce;color:#774907}\n.note {font-size:15px;color:#65420a;border-left:3px solid #c98100;padding:12px;background:#fff2cf;margin:4px 0 12px;border-radius:4px}\n.muted,.context {line-height:1.5;color:var(--muted);font-size:15px;margin:12px 0}\n.context {font-weight:600;margin:0}\n.primary,.secondary {width:100%;border-radius:10px;min-height:50px;padding:12px;background:var(--accent);color:white;margin:6px 0}\n.secondary {background:#fff;color:var(--accent);border:1px solid var(--accent)}\n.link {color:var(--accent);font-size:14px}\nnav {flex:none;justify-content:space-around;background:white;border-top:1px solid var(--line);padding-bottom:env(safe-area-inset-bottom)}\n.tab {color:#556879;position:relative;gap:8px;justify-content:center;min-height:58px;flex:1;font-size:15px}\n.tab[aria-current] {color:var(--accent)}\n.tab[aria-current]::before {position:absolute;content:\"\";height:3px;top:0;width:68px;background:currentColor}\n.people {margin-top:12px}\n.avatar {display:grid;place-items:center;min-width:44px;height:44px;background:#dfedf6;color:#244864;font-weight:700;border-radius:50%;font-size:15px}\n.person,.thread {gap:12px;padding:12px}\n.thread .meta {display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}\n.messages {display:flex;flex-direction:column;gap:12px;padding:8px 0}\n.bubble {padding:12px 14px;border:1px solid var(--line);background:white;max-width:90%;border-radius:12px 12px 12px 2px;align-self:start;white-space:pre-wrap}\n.bubble strong {font-size:13px;color:var(--muted);display:block;margin-bottom:4px}\n.own {border-color:#b5e3d8;background:var(--green);align-self:end;border-radius:12px 12px 2px}\n.own strong {color:#005647}\ntextarea {padding:12px;resize:vertical;display:block}\n@media(min-width:560px) and (pointer:fine) {\n  dialog {height:min(94dvh,920px);border-radius:18px;box-shadow:0 18px 56px #102e4830}\n  main {padding-inline:20px}\n  header {padding-inline:22px}\n}\n@media(hover:hover) {.row:hover,.person:hover,.thread:hover {border-color:var(--accent)}}\n@media(max-width:359px){\n  header {padding-inline:10px}\n  .brand {font-size:16px}\n  .brand svg {width:20px;margin-right:4px}\n  .flag,.small {font-size:11px}\n  main {padding-inline:10px}\n  .filters button {font-size:13px}\n  .row {gap:2px;padding:12px 10px}\n  .time {font-size:20px}\n}\n@media(max-height:500px){\n  header {padding-block:0 6px} h1 {font-size:20px;margin:0}\n  .tab {min-height:44px}\n}\n.check,.choice,summary {cursor:pointer;min-height:46px;display:flex;align-items:center;font-size:15px;gap:10px;padding:8px 10px;background:white;border-bottom:1px solid var(--line);line-height:1.35}\n.check input {accent-color:var(--accent);width:21px;height:21px;flex:none;cursor:pointer}\n.check:has(input:checked) {background:#e2f5ee}\n.fold,.preview,.choice {background:white;border-radius:10px;margin-bottom:8px;border:1px solid var(--line);overflow:hidden}\nsummary {font-weight:650;justify-content:space-between;border:0;padding:12px}\nsummary::after {content:\"+\";font-size:19px;color:var(--accent)}\n.fold[open] summary::after {content:\"−\"}\ndl {padding:0 12px 12px;margin:0}\ndt {margin-top:10px;font-size:13px;color:var(--muted)}\ndd {margin:2px 0}\n.preview {padding:14px;white-space:pre-wrap;overflow-wrap:anywhere;line-height:1.5}\n.preview strong {display:block;color:var(--accent);margin-bottom:6px}\n.actions {display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}\n.actions button {padding:7px 4px;min-height:44px;font-size:15px;margin:0 0 8px}\n.choice {width:100%;text-align:left;justify-content:space-between}\n.choice[aria-pressed=true] {border-color:var(--accent);background:var(--green);color:var(--accent)}\n.choice strong {font-variant-numeric:tabular-nums}\n.reminder {color:#783510;background:#fff0d6;padding:8px 10px;margin-bottom:10px;border-radius:6px;font-size:14px;font-weight:600}\n.worker {background:#fff;display:flex;align-items:stretch;border-radius:10px;margin-bottom:8px;border:1px solid var(--line);overflow:hidden}\n.worker .check {flex:none;width:46px;justify-content:center;border:none;padding:0}\n.worker .check span {position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)}\n.worker .person {min-width:0;gap:4px;flex:1;margin:0;padding:10px 10px 10px 2px;border:0}\n.worker .avatar {display:none}\n.worker .check:has(input:checked)+.person {background:#e2f5ee}\n.worker:focus-within {outline:2px solid #2281c8}\n.positive,.warn {font-size:13px;display:block;font-weight:600;margin-top:3px;color:var(--accent)}\n.warn {color:#9a370a}\n.cancelLink,.danger {min-height:48px;color:#a52a35;width:100%;margin:12px 0}\n.danger {background:#a52a35;color:white;border-radius:10px;padding:12px}\nselect.lookup {font:inherit;color:var(--ink);margin:8px 0}\n.stick {position:sticky;top:0;z-index:1;box-shadow:0 0 0 6px var(--paper)}\n.selection:not(:empty) {position:sticky;bottom:0;background:#fff;box-shadow:0 0 0 6px var(--paper),0 -6px 12px #11284025;border-radius:10px;padding:6px 8px;display:flex;gap:6px;flex-wrap:wrap;align-items:center}\n.selection .primary {flex:1;font-size:15px;margin:0}\n.selection .warn {width:100%}\n.selection .link {min-width:56px}\n.selection .primary,.selection .link {padding:6px}\nmain:has(.selection:not(:empty)) {scroll-padding-bottom:118px}\n@media(max-width:359px){.actions button,.selection .primary {font-size:14px}}";
const initialUrl=location.href;
const finding=new URL(initialUrl).searchParams.get('page')==='findvikar';
function rightPage() {
  const url = new URL(location.href);
  const pages = url.searchParams.getAll('page');
  const shifts=url.searchParams.getAll('vagt_avail_id');
  return window.self === window.top && location.href===initialUrl && url.origin === 'https://ajourcare.temponizer.dk'
    && ['/', '/index.php'].includes(url.pathname) && pages.length === 1 &&
    (pages[0]==='freevagter' || (finding && shifts.length===1 && /^[1-9]\d*$/.test(shifts[0])));
}
function visible(node) {
  if (!node?.isConnected || !node.getClientRects().length) return false;
  for (let el=node; el; el=el.parentElement) {
    if (el.hidden || el.getAttribute('aria-hidden') === 'true') return false;
    const s = getComputedStyle(el);
    if (s.display === 'none' || s.visibility !== 'visible' || s.contentVisibility === 'hidden' ||
      Number(s.opacity) === 0 || s.clip !== 'auto' || s.clipPath !== 'none' || s.filter !== 'none' ||
      (s.maskImage && s.maskImage !== 'none')) return false;
  }
  return true;
}
function readable(rect,element) {
  if (!rect.width || !rect.height) return false;
  for(let el=element;el && el!==document.body;el=el.parentElement){
    const s=getComputedStyle(el);
    const transparent=color=>/^(?:transparent|rgba\([^)]+,\s*0(?:\.0+)?\)|[^()]+\([^)]*\/\s*0%?\))$/.test(color);
    if (transparent(s.color) || transparent(s.webkitTextFillColor) || s.fontSize==='0px') return false;
    const box=el.getBoundingClientRect();
    if (['hidden','clip'].includes(s.overflowX) && (rect.left<box.left-1 || rect.right>box.right+1)) return false;
    if (['hidden','clip'].includes(s.overflowY) && (rect.top<box.top-1 || rect.bottom>box.bottom+1)) return false;
  }
  return true;
}
function label(root) {
  if (!visible(root)) return '';
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const words = [];
  for (let text; (text=walker.nextNode());) {
    const parent=text.parentElement;
    if (!text.data.trim() || !visible(parent) || parent.closest('button,input,textarea,select,script,style,svg,[role="button"],[role="tooltip"],[contenteditable]')) continue;
    if (parent.closest('table') !== root.closest('table') || parent.closest('tr') !== root.closest('tr')) continue;
    const range=document.createRange();
    range.selectNodeContents(text);
    const rects=[...range.getClientRects()];
    if (!rects.length || !rects.every(r=>readable(r,parent))) continue;
    words.push(text.data.trim());
  }
  return words.join(' ').replace(/\s+/g,' ').trim();
}
function interest(row,id,kind) {
  const boxes=[...row.querySelectorAll('[id*="interesse"][id*="display_number"]')].filter(el=>el.closest('tr') === row);
  if (boxes.length!==1) return null;
  const match=boxes[0].id.match(/display_number_(\d+)_(single|multi)$/i);
  if (!match || match[1]!==id || match[2].toLowerCase()!==kind) return null;
  const value=label(boxes[0]);
  return /^\d+$/.test(value) && Number.isSafeInteger(Number(value)) ? Number(value) : null;
}
// Accept only the ordinary, visible Book vagt link on the same single shift.
function jobLink(row,kind,id){
  if(kind!=='single')return '';
  const paths=new Set();
  for(const a of row.querySelectorAll('a[href]')){
    if(a.closest('tr')!==row || !visible(a) || a.closest('[aria-disabled="true" i],[disabled],[inert]') ||
      a.hasAttribute('download') || getComputedStyle(a).pointerEvents==='none' ||
      ![...a.getClientRects()].some(r=>r.width>0 && r.height>0))continue;
    let url;
    try {url=new URL(a.href)} catch {continue}
    const q=url.searchParams;
    if(!q.getAll('page').includes('findvikar'))continue;
    if(url.origin!==location.origin || url.username || url.password || url.hash ||
       !['/','/index.php'].includes(url.pathname) || [...q].length!==2 ||
       q.get('page')!=='findvikar' || q.get('vagt_avail_id')!==id ||
       !/^[1-9]\d*$/.test(id))return '';
    paths.add(url.pathname+'?page=findvikar&vagt_avail_id='+id);
  }
  return paths.size===1?[...paths][0]:'';
}
function visibleJob(){
  const cells=[...document.querySelectorAll('td')].filter(c=>c.childElementCount<4 && c.innerText.trim()==='Bestillings nr:' && visible(c));
  if(cells.length!==1)return null;
  const table=cells[0].closest('table');
  if(!table)return null;
  const map=new Map();
  const allowed=['Bestillings nr:','Kunde navn:','Dato:','Tidspunkt:','Uddannelse:','Kompetencer:','Indlagt pause:','Antal timer:','Kurser & attester:','Info til booker:'];
  for(const row of table.rows)for(const cell of row.cells){
    const key=cell.innerText.trim();
    if(!allowed.includes(key)||label(cell)!==key)continue;
    if(map.has(key))return null;
    map.set(key,label(cell.nextElementSibling));
  }
  const [order,customer,date,time,role]=allowed.map(k=>map.get(k));
  if(order!==new URL(location.href).searchParams.get('vagt_avail_id')||!date||!time||!customer||!role)return null;
  const active=categories().filter(tab=>tab.classList.contains('ver5tab_on'));
  if(active.length!==1)return null;
  const category=label(active[0]);
  if(!/^(Matcher|Opdateret|Ikke opdateret|Frasorteret indst\.|Resten|Kandidater)(\s*-\s*Andre udd\.)?\s*(\(\d+\))?$/i.test(category))return null;
  return {order,customer,date,time,role,category,extra:allowed.slice(5).map(k=>[k.slice(0,-1),map.get(k)||'Ikke aflæst'])};
}
function categories(){
  return [...document.querySelectorAll('.worker-tab')].filter(visible);
}
function showCategories(job){
  if(!rightPage() || !finding || !job || JSON.stringify(visibleJob())!==JSON.stringify(job))return false;
  const first=categories()[0];
  if(!first)return false;
  first.scrollIntoView({block:'center',inline:'start',behavior:'instant'});
  return true;
}
function workerList() {
  const job=visibleJob();
  const reject={items:[],partial:true};
  if(!job)return reject;
  const headers=[...document.querySelectorAll('tr')].filter(h=>h.cells.length===19 && h.cells[8].tagName==='TH' &&
    h.cells[8].colSpan===2 && h.cells[18].colSpan===6 && visible(h) &&
    [[8,'Navn'],[9,'VIGTIG'],[11,'Kalender'],[12,'Titel'],[15,'Ønsker']].every(([i,k])=>label(h.cells[i])===k) &&
    (!visible(h.cells[16]) || label(h.cells[16]).toUpperCase()==='KM'));
  if(headers.length!==1)return reject;
  const table=headers[0].closest('table');
  const rows=[...document.querySelectorAll('tr[id^="row_"]')].filter(visible);
  if(!table || rows.some(r=>r.closest('table')!==table))return reject;
  const ids=new Map();
  for(const row of rows) ids.set(row.id,(ids.get(row.id)||0)+1);
  const items=[];
  for(const row of rows) {
    const key=row.id;
    const id=key.match(/^row_([1-9]\d*)$/)?.[1];
    if(!id || ids.get(key)!==1) continue;
    if(row.cells.length!==25 || [...row.cells].some(c=>c.colSpan!==1 || c.rowSpan!==1) ||
      !row.cells[0].querySelector('input[type="checkbox"]'))continue;
    const links=[...row.querySelectorAll('a[href*="page=showvikaroplysninger"]')].filter(a=>a.closest('tr')===row && visible(a));
    const names=new Set();
    const pictures=[...row.querySelectorAll('img[src*="/vikarimages/"]')].filter(img=>img.closest('tr')===row && visible(img));
    if(pictures.some(img=>!img.getAttribute('src').split('/vikarimages/')[1]?.startsWith(id+'/'))) continue;
    if(!pictures.length && !links.some(a=>label(a)==='Kommunikation')) continue;
    const valid=links.every(link=>{
      let u;
      try { u=new URL(link.href); } catch { return false; }
      const p=u.searchParams;
      if(u.origin!==location.origin || !['/','/index.php'].includes(u.pathname) ||
        p.getAll('page').length!==1 || p.get('page')!=='showvikaroplysninger' ||
        p.getAll('vikar_id').length!==1 || p.get('vikar_id')!==id) return false;
      const name=label(link);
      if(link.closest('td')===row.cells[9] && name && !/^(\d+|Kalender|Stamdata|Kommunikation|Log|Profil)$/i.test(name)) names.add(name);
      return true;
    });
    if(!valid || names.size!==1) continue;
    const [name]=names;
    const [note,calendar,title,dist]=[10,12,13,17].map(i=>label(row.cells[i]));
    const km=visible(headers[0].cells[16]) && /^\d+([,.]\d+)?\s*km$/i.test(dist)?dist:'Afstand ukendt';
    const data={name,note,calendar,title,km};
    items.push({key,row,...data,signature:JSON.stringify([job,data,id])});
  }
  const names=new Map();
  for(const item of items) {
    const k=item.name.toLocaleLowerCase('da');
    names.set(k,(names.get(k)||0)+1);
  }
  const unique=items.filter(item=>names.get(item.name.toLocaleLowerCase('da'))===1);
  const expected=job.category.match(/\((\d+)\)$/)?.[1];
  if(expected!==undefined && rows.length>Number(expected))return reject;
  return {job,items:unique,partial:rows.length!==unique.length || (expected!==undefined && Number(expected)!==unique.length)};
}
function read() {
  const unavailable={items:[],partial:true};
  if (!rightPage()) return unavailable;
  if (finding) return workerList();
  const keys=['Dato','Tidsrum','Uddannelse','Kunde'];
  const candidates=[];
  for (const header of new Set([...document.querySelectorAll('th')].map(th=>th.closest('tr')))) {
    if (!visible(header)) continue;
    const labels=[...header.cells].map(label);
    if (!keys.every(k=>labels.filter(v=>v===k).length===1)) continue;
    if ([...header.cells].some(c=>c.colSpan!==1 || c.rowSpan!==1)) continue;
    candidates.push({header,labels});
  }
  if (candidates.length!==1) return unavailable;
  const {header,labels}=candidates[0];
  const table=header.closest('table');
  if (!table || [...table.rows].some(r=>[...r.cells].some(c=>c.rowSpan!==1))) return unavailable;
  const rows=[...table.rows].filter(r=>r!==header && visible(r));
  const occurrences=new Map();
  for (const r of rows) {
    const key=r.id.toLowerCase();
    occurrences.set(key,(occurrences.get(key)||0)+1);
  }
  const items=[];
  let partial=[...document.querySelectorAll('tr[id^="vagtrow_" i]')].some(r=>r.closest('table')!==table && visible(r));
  for (const row of rows) {
    const m=/^vagtrow_(single|multi)(\d+)$/i.exec(row.id);
    if (!m || occurrences.get(row.id.toLowerCase())!==1 || row.cells.length!==labels.length ||
      [...row.cells].some(c=>c.colSpan!==1 || c.rowSpan!==1)) {
      partial=true;
      continue;
    }
    const kind=m[1].toLowerCase();
    const [date,time,role,customer]=keys.map(k=>label(row.cells[labels.indexOf(k)]));
    const order=labels.filter(v=>v==='BestilNr').length===1?label(row.cells[labels.indexOf('BestilNr')]):'';
    if (!date || !time || !role || !customer) { partial=true; continue; }
    const count=interest(row,m[2],kind);
    const link=order && order!==m[2]?'':jobLink(row,kind,m[2]);
    const data={date,time,role,customer,order,count,kind,link};
    items.push({...data,key:row.id,row,signature:JSON.stringify(data)});
  }
  return {items,partial};
}
let clearHighlight=()=>{};
function unchanged(item){
  const current=read().items.filter(v=>v.key===item.key);
  return current.length===1 && current[0].row===item.row && current[0].signature===item.signature;
}
function openWorkers(item){
  if(finding || !item.link || !unchanged(item))return false;
  location.assign(location.origin+item.link);
  return true;
}
function mark(item) {
  clearHighlight();
  if(!unchanged(item))return false;
  const {row}=item;
  row.scrollIntoView({block:'center',inline:'nearest',behavior:'instant'});
  const animation=row.animate([{outline:'4px solid #006c72',backgroundColor:'#dbfbef'},
    {outline:'4px solid #006c72',backgroundColor:'#dbfbef'}],{duration:4800});
  const observer=new MutationObserver(()=>clear());
  const clear=()=>{
    observer.disconnect();
    animation.cancel();
    window.removeEventListener('pagehide',clear);
    window.removeEventListener('popstate',clear);
    if(clearHighlight===clear) clearHighlight=()=>{};
  };
  observer.observe(row,{subtree:true,attributes:true,childList:true,characterData:true});
  observer.observe(row.parentElement,{childList:true});
  animation.onfinish=clear;
  animation.oncancel=()=>{observer.disconnect();window.removeEventListener('pagehide',clear);window.removeEventListener('popstate',clear)};
  window.addEventListener('pagehide',clear);
  window.addEventListener('popstate',clear);
  clearHighlight=clear;
  return true;
}
if (rightPage() && typeof HTMLDialogElement!=='undefined' && HTMLDialogElement.prototype.showModal)
  mount({read,finding,mark,openWorkers,showCategories});
})();
