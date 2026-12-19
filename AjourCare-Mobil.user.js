// ==UserScript==
// @name         AjourCare Mobil · Læsevisning
// @namespace    dk.ajourcare.mobil.local
// @version      0.6.2
// @description  Læsevisning af vagter, vikarer og overlevering i egen SharePoint-session.
// @match        https://ajourcare.temponizer.dk/
// @match        https://ajourcare.temponizer.dk/index.php
// @match        https://vipvikaraps.sharepoint.com/sites/Vikarkonsulenter
// @match        https://vipvikaraps.sharepoint.com/sites/Vikarkonsulenter/
// @match        https://vipvikaraps.sharepoint.com/sites/Vikarkonsulenter/?*
// @match        https://vipvikaraps.sharepoint.com/sites/Vikarkonsulenter/SitePages/*
// @match        https://vipvikaraps.sharepoint.com/sites/Vikarkonsulenter/Lists/TemponizerOverlevering/AllItems.aspx*
// @match        https://ajourcare.temponizer.dk/index.php?page=freevagter*
// @match        https://ajourcare.temponizer.dk/?page=freevagter*
// @match        https://ajourcare.temponizer.dk/index.php?page=findvikar&*
// @match        https://ajourcare.temponizer.dk/?page=findvikar&*
// @match        https://ajourcare.temponizer.dk/index.php?vagt_avail_id=*&page=findvikar*
// @match        https://ajourcare.temponizer.dk/?vagt_avail_id=*&page=findvikar*
// @sandbox      DOM
// @connect      vipvikaraps.sharepoint.com
// @grant        GM_xmlhttpRequest
// @grant        GM_getTab
// @grant        GM_saveTab
// @run-at       document-idle
// @noframes
// @updateURL    none
// @downloadURL  none
// ==/UserScript==
(() => {
'use strict';
function mount(source) {
  const embedded=Boolean(source.embedded);
  const tag=embedded?'ac-mobil-overlevering':'ac-mobil-pilot';
  if (!document.body || document.querySelector(tag) || !window.HTMLDialogElement) return;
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
    btn.addEventListener('click',e=>{if(!embedded||e.isTrusted)fn(e)});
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
  const host=el(tag);
  const root=host.attachShadow({mode:embedded?'closed':'open'});
  const dialog=el('dialog');
  dialog.setAttribute('aria-label',demo?'AjourCare mobil, fiktive data':source.handover?'Overlevering i SharePoint':'Mobilvisning af Temponizer');
  const launcher=button(demo?'Åbn demo':source.handover?'Overlevering':'Mobilvisning',e=>{if(demo||e.isTrusted)open()},'launch');
  const style=el('style','',css);
  if(embedded)root.append(style,dialog);else root.append(style,launcher,dialog);
  for(const name of ['keydown','keyup','keypress','input','change','click','pointerdown','pointerup','submit']) {
    root.addEventListener(name,e=>e.stopPropagation());
  }
  document.body.append(host);
  const workers=!!source.finding;
  const inside=embedded?()=>host.isConnected&&dialog.open&&source.parentOpen()&&officePage():null;
  const transfer=source.handover?handoverPanel({el,button,screenView,alert:t=>alert(t),dialog,close,inside}):null;
  let leavePanel=null,stopInterests=null;
  function endInterests(){
    stopInterests?.();stopInterests=null;
  }
  function showTransfer(event){
    if(!event?.isTrusted||event.currentTarget?.closest('dialog')!==dialog||!dialog.open||
       embedded||demo||leavePanel)return;
    const start=location.href;
    const evidence=snapshot?.evidence;
    const validParent=()=>dialog.open&&host.isConnected&&location.href===start&&officePage()&&
      evidence?.isConnected&&visible(evidence);
    if(!validParent()){close();return}
    stopWaiting();
    const position=main.scrollTop;
    leavePanel=mount({handover:true,embedded:true,arrived:true,
      parentOpen:validParent,
      onExit:()=>{
        leavePanel=null;
        if(!dialog.open)return;
        if(!validParent()){close();return}
        if(source.home)return;
        const refreshed=source.read();
        if(!refreshed.evidence){close();return}
        if(workers&&refreshed.job?.category!==snapshot?.job?.category)clearOptions();
        snapshot=refreshed;list();main.scrollTop=position;
      }});
  }
  let filter='Alle', query='', snapshot, main, title, offset=0;
  let features,guard;
  let distance='',profession='',sort='',panelOpen=false;
  function clearOptions(){distance='';profession='';sort='';panelOpen=false}
  function reset(){
    clearOptions();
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
    if(dialog.open||(!demo&&!transfer&&!officePage()))return;
    scale();
    if(transfer&&!(embedded?officePage():atWorkSite()))return;
    if(!demo){
      const start=location.href;
      guard=setInterval(()=>{if(!host.isConnected || !dialog.open || location.href!==start || document.hidden || (!transfer&&!officePage()) || (inside&&!inside()))close()},240);
    }
    if(transfer){
      dialog.showModal();
      transfer.load();
      return;
    }
    reset();
    dialog.showModal();
    list();
  }
  function close(){
    stopWaiting();endInterests();clearInterval(guard);
    if(dialog.open) dialog.close();
    leavePanel?.();leavePanel=null;
    transfer?.end();clearOptions();
    dialog.replaceChildren();
    snapshot=null; main=null; title=null; query=''; offset=0;
    if(embedded){
      window.removeEventListener('resize',scale);
      window.removeEventListener('pagehide',close);
      window.removeEventListener('popstate',close);
      window.removeEventListener('hashchange',close);
      document.removeEventListener('visibilitychange',hidePanel);
      host.remove();source.onExit();
    }
  }
  function screenView(heading,back,active='Vagter') {
    stopWaiting();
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
    strip.append(el('span','flag',demo?'Fiktive data':'Læs · 0.6.2'),
      demo ? button('Nulstil demo',()=>{source.reset(); reset(); list('Demoen er nulstillet.')},'plain small') : button(embedded&&!back?'Tilbage':'Luk',close,'plain'));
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
  const interestText=n=>n===1?'1 interesseret':n+' interesserede';
  function interestHeader(s,canOpen){
    const top=el('span','between');
    top.append(el('span','date',s.date));
    if(!Number.isSafeInteger(s.count)||s.count<0)return top;
    const text=s.kind==='multi'?s.count+(s.count===1?' markering':' markeringer'):interestText(s.count);
    if(canOpen){
      const jump=button(text,e=>showInterests(s,e),'interestJump');
      jump.append(icon('arrow'));
      jump.setAttribute('aria-label','Vis interesserede · '+text+' · '+s.customer+' · '+s.date+' '+s.time);
      top.append(jump);
    }else top.append(el('span','badge'+(s.count>0?' yes':''),text));
    return top;
  }
  function card(s,mode='plain') {
    const line=el('span','card');
    if(workers) {
      line.append(el('strong','customer',s.name),el('span','meta',[s.title,s.km,s.calendar].filter(Boolean).join(' · ')));
      if(s.note)line.append(el('span','warn',s.note));
      return line;
    }
    const group=s.kind==='multi';
    if(mode!=='split')line.append(interestHeader(s,mode==='action'));
    const time=el('strong','time',s.time);
    if(group) time.append(el('span','group','Multivagt'));
    line.append(time,el('span','customer',s.customer),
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
  function showInterests(s,event){
    if(demo||workers||stopInterests||!s.interestId||!event?.isTrusted||
       !dialog.open||event.currentTarget?.closest('dialog')!==dialog||!officePage())return;
    if(main.querySelector('.result'))offset=main.scrollTop;
    const back=()=>{
      endInterests();
      if(!officePage()){close();return}
      snapshot=source.read();list('',s.key);
    };
    const area=screenView('Interesserede',back);
    const active=()=>host.isConnected&&dialog.open&&area===main&&area.isConnected;
    const status=el('p','muted','Henter interesselisten …');
    status.setAttribute('role','status');
    area.append(card(s),status);
    const original=()=>button('Vis i Temponizer',()=>{endInterests();handoff(()=>source.mark(s))},'secondary');
    const failed=changed=>{
      area.replaceChildren(alert(changed?'Vagten eller interesselisten er ændret. Vælg vagten igen.':
        'Interesselisten kunne ikke bekræftes. Kontrollér den grønne firkant i Temponizer.'),button('Læs listen igen',back,'primary'));
      if(!changed&&officePage()&&unchanged(s))area.append(original());
    };
    const show=(people,live)=>{
      status.className='caption';
      status.textContent=live?'Fra det åbne interessevindue':'Hentet kl. '+new Date().toLocaleTimeString('da-DK',{hour:'2-digit',minute:'2-digit'});
      for(const person of people){
        const entry=el('div','interestPerson');
        const lines=el('div','lines');
        lines.append(el('strong','customer',person.name),el('span','meta',person.role),el('span','meta','Vist interesse '+person.date));
        entry.append(icon('person'),lines);area.append(entry);
      }
      area.append(el('p','muted','Interesse er ikke en booking. Kontrollér vikarens fulde navn og aftalen i Temponizer.'));
      if(s.link)area.append(button('Find vikarer',e=>{endInterests();handoff(()=>source.openWorkers(s,e))},'primary'));
      area.append(original());
    };
    stopInterests=watchInterests(s,snapshot.evidence,active,show,failed);
  }
  function details(s) {
    const area=screenView(workers?'Vikar':demo?'Find vikar':'Vagtdetaljer',()=>list('',s.key));
    area.append(card(s,!demo&&s.interestId?'action':'plain'));
    if(demo) return features.candidates(s,area);
    if(workers && snapshot.job)jobInfo(snapshot.job,area);
    if(s.link){
      area.append(button('Se vikarer',e=>handoff(()=>source.openWorkers(s,e)),'primary'),
        el('p','muted','Åbner den valgte kategori på Book vagt. Du kan skifte kategori under Vikarkategorier.'));
    }
    if(!s.link)area.append(el('p','muted',workers?
      'Find den markerede vikar på Book vagt. Kontrollér navn, nummer og vagt, før du kontakter eller booker vikaren i Temponizer.':
      s.kind==='multi'?'Samme vikar kan have markeret flere delvagter. Vælg den enkelte vagt i gruppen i Temponizer. Gruppens størrelse er ukendt.':
      'Åbn Book vagt på den markerede række i Temponizer for at finde eller kontakte en vikar.'));
    area.append(button('Vis i Temponizer',()=>handoff(()=>source.mark(s)),s.link?'secondary':'primary'));
  }
  let cancelWait=null;
  function stopWaiting(){cancelWait?.();cancelWait=null}
  function waitForWorkers(area,until){
    let timer,due=Infinity,finished=false;
    const valid=()=>!finished&&area===main&&area.isConnected&&dialog.open&&officePage();
    const observer=new MutationObserver(()=>schedule(240));
    function stop(){
      finished=true;clearTimeout(timer);observer.disconnect();
    }
    function schedule(delay){
      const now=Date.now(),next=Math.min(now+delay,until);
      if(finished||next>=due)return;
      clearTimeout(timer);
      due=next;
      timer=setTimeout(check,Math.max(0,due-now));
    }
    function check(){
      timer=null;due=Infinity;
      if(!valid()){stop();return}
      const next=source.read();
      if(!valid()){stop();return}
      const expired=Date.now()>=until;
      const changed=snapshot.issue!==next.issue||snapshot.evidence!==next.evidence||
        JSON.stringify(snapshot.job)!==JSON.stringify(next.job)||next.items.length!==snapshot.items.length||
        next.items.some((x,i)=>x.signature!==snapshot.items[i].signature||x.row!==snapshot.items[i].row);
      if(expired||changed||(!next.wait&&!next.follow)){
        stop();
        if(expired&&!changed&&!snapshot.wait){snapshot.follow=false;return}
        if(snapshot.job?.category!==next.job?.category)clearOptions();
        snapshot=expired?{...next,wait:false,follow:false}:next;
        list('','',until);
        return;
      }
      schedule(900);
    }
    cancelWait=stop;
    observer.observe(document.body,{subtree:true,childList:true,characterData:true,attributes:true,attributeFilter:['class','hidden','style']});
    schedule(200);
  }
  function reread() {stopWaiting();reset();list()}
  function jobInfo(job,area){
    area.append(el('strong','customer',job.customer),el('div','context',job.date+' · '+job.time+' · '+job.role));
    const info=el('details','fold'),dl=el('dl');
    for(const [name,value] of [['Bestillingsnr.',job.order],...job.extra])dl.append(el('dt','',name),el('dd','',value));
    info.append(el('summary','','Vagtinfo'),dl);
    const group=el('div','between');
    group.append(el('div','context',job.category),
      button('Vis kategorier',()=>handoff(()=>source.showCategories(job)),'link'));
    const tabs=el('details','fold');
    tabs.append(el('summary','','Vikarkategorier'));
    for(const entry of job.tabs){
      if(entry===job.category)tabs.append(el('div','category active',entry+' · Valgt'));
      else{
        const tab=button(entry,()=>handoff(()=>source.showCategories(job,entry)),'category chooseTab');
        tab.setAttribute('aria-label','Vis '+entry);
        tab.append(icon('arrow'));tabs.append(tab);
      }
    }
    tabs.append(el('div','notice','Vælg en kategori her for at finde den i Temponizer. Tryk på den markerede fane, og åbn Mobilvisning igen.'));
    area.append(info,tabs,group);
  }
  function list(message='',key='',until=Date.now()+10000){
    const {items,partial}=snapshot;
    const area=screenView(source.home?'Overblik':workers?'Find vikar':'Ledige vagter');
    if(source.home){
      area.append(button('Ledige vagter',e=>switchPage(freeList,e),'primary'),
        button('Overlevering',showTransfer,'secondary'),
        el('p','muted','Overlevering vises her med din arbejdskonto. Læsning kvitterer ikke som Set.'));
      return;
    }
    if(!demo&&(snapshot.evidence||workers)){
      const nav=el('nav');
      if(workers)nav.append(button('Ledige vagter',e=>switchPage(freeList,e),'tab'));
      if(snapshot.evidence){
        const transferLink=button('Overlevering',showTransfer,'tab');
        transferLink.prepend(icon('chat'));
        nav.append(transferLink);
      }
      dialog.append(nav);
    }
    if(message) area.append(alert(message));
    if(!demo){
      const info=el('div','between info');
      info.append(el('span','','Kun synlige rækker på siden'),button('Læs listen igen',reread,'link'));
      area.append(info);
    }
    if(workers&&snapshot.wait){
      if(snapshot.job){
        const job=snapshot.job;
        area.append(el('strong','customer',job.customer),el('div','context',job.date+' · '+job.time+' · '+job.role),el('p','muted',job.category));
      }
      const note=el('div','loadingJob','Venter på Temponizer. '+snapshot.issue);
      note.setAttribute('role','status');
      area.append(note,el('p','muted','Visningen opdateres automatisk i op til 10 sekunder.'),
        button('Vis originalsiden',close,'secondary'));
      waitForWorkers(area,until);
      return;
    }
    if(workers&&snapshot.follow)waitForWorkers(area,until);
    if(snapshot.job)jobInfo(snapshot.job,area);
    if(!items.length){
      if(workers&&snapshot.issue){
        area.append(alert(snapshot.issue),el('p','muted','Kontrollér den åbne vagt og kategori i Temponizer. Tryk derefter på Mobilvisning.'),
          button('Vis originalsiden',close,'secondary'));
        return;
      }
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
    const filters=el('div','filters'+(!workers&&!demo?' extraChoices':''));
    const result=el('div','result');
    const count=el('div','caption');
    count.setAttribute('role','status');
    const km=s=>/^\d+([,.]\d+)?\s*km$/i.test(s.km)?Number.parseFloat(s.km.replace(',','.')):Infinity;
    if(workers){
      const folder=el('details','fold optionBox'),heading=el('summary','','Filtre og sortering');
      folder.open=panelOpen;folder.addEventListener('toggle',()=>{if(folder.isConnected)panelOpen=folder.open});
      const box=el('div','options');
      const field=(name,element)=>{
        const label=el('label','',name);
        element.setAttribute('aria-label',name);
        label.append(element);box.append(label);
      };
      const choose=(name,values,selected,onchange)=>{
        const sel=el('select','lookup');
        for(const [value,title] of values){
          const opt=el('option','',title);
          opt.value=value;opt.selected=value===selected;sel.append(opt);
        }
        field(name,sel);sel.addEventListener('change',()=>{onchange(sel.value);show()});
      };
      const titles=[...new Set(items.map(i=>i.title).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'da'));
      choose('Faggruppe',[['','Alle'],...titles.map(t=>[t,t])],profession,v=>profession=v);
      const limit=el('input','lookup');limit.inputMode='decimal';limit.type='text';limit.autocomplete='off';limit.value=distance;limit.placeholder='Alle';
      field('Maks. km',limit);limit.addEventListener('input',()=>{distance=limit.value.trim();show()});
      choose('Sortér efter',[['','Temponizer'],['km','Kortest afstand'],['name','Navn A–Å']],sort,v=>sort=v);
      box.append(button('Nulstil',()=>{clearOptions();list()},'link'));
      folder.append(heading,box);
      area.append(bar,folder);
    }
    function show(){
      const term=query.trim().toLocaleLowerCase('da');
      let unknownKm=0;
      const limit=distance===''?Infinity:/^\d+([,.]\d+)?$/.test(distance)?Number(distance.replace(',','.')):NaN;
      const matches=items.filter(s=>{
        if(filter==='Med interesse' && !(s.count>0)) return false;
        if(filter==='0 interesserede'&&s.count!==0)return false;
        if(filter==='Ukendt'&&s.count!==null)return false;
        if(filter==='Multivagter' && s.kind!=='multi') return false;
        const text=workers?[s.name,s.title,s.note]:[s.date,s.time,s.role,s.customer,s.order];
        if(!text.join(' ').toLocaleLowerCase('da').includes(term))return false;
        if(!workers)return true;
        if(profession && s.title!==profession)return false;
        if(distance!==''&&!Number.isFinite(km(s))){unknownKm++;return false}
        return km(s)<=limit;
      });
      if(sort==='km')matches.sort((a,b)=>km(a)-km(b));
      if(sort==='name')matches.sort((a,b)=>a.name.localeCompare(b.name,'da'));
      const multi=matches.filter(s=>s.kind==='multi').length;
      const single=matches.length-multi;
      count.textContent=workers?(matches.length===1?'1 vist vikar':matches.length+' viste vikarer'):
        single+' enkeltvagt'+(single===1?'':'er')+'  ·  '+multi+' multivagt'+(multi===1?'':'er');
      if(workers){
        if(profession)count.textContent+=' · '+profession;
        if(distance)count.textContent+=' · '+(Number.isFinite(limit)?'maks. '+distance+' km':'Ugyldig afstand');
        if(unknownKm)count.textContent+=' · '+unknownKm+' med ukendt afstand er udeladt';
      }
      if(!demo && filter==='Med interesse'){
        const unknown=items.filter(s=>s.count===null && [s.date,s.time,s.role,s.customer,s.order].join(' ').toLocaleLowerCase('da').includes(term)).length;
        if(unknown)count.textContent=matches.length+' med bekræftet interesse · '+unknown+' med ukendt interessetal';
      }
      if(!demo&&filter==='Ukendt')count.textContent=matches.length+' med ukendt interessetal';
      if(!demo&&filter==='0 interesserede')count.textContent=matches.length+' med bekræftet nul interesserede';
      for(const b of filters.children)b.setAttribute('aria-pressed',String(filter===b.textContent));
      result.replaceChildren();
      if(!matches.length){
        result.append(alert('Ingen viste rækker passer til din søgning.'),button('Ryd søgning og filtre',()=>{query='';filter='Alle';clearOptions();list()},'secondary'));
      }
      for(const s of matches){
        const btn=button('',()=>{offset=area.scrollTop;details(s)},'row');
        const interactive=!workers&&!demo&&s.interestId;
        btn.append(card(s,interactive?'split':'plain'),icon('arrow'));
        if(s.key===key) btn.dataset.selected='true';
        if(!workers&&!demo&&(s.link||interactive)){
          const group=el('div','shiftWithLink');
          if(interactive)group.append(interestHeader(s,true));
          group.append(btn);result.append(group);
          if(!s.link)continue;
          const line=el('div','jumpRow');
          const quick=button('Find vikarer',e=>handoff(()=>source.openWorkers(s,e)),'jump');
          quick.append(icon('arrow'));
          line.append(el('span','meta','Enkeltvagt'),quick);
          group.append(line);
        }else result.append(btn);
      }
    }
    input.addEventListener('input',()=>{query=input.value;show()});
    if(!workers) for(const name of ['Alle','Med interesse','Multivagter',...demo?[]:['0 interesserede','Ukendt']]){
      filters.append(button(name,()=>{filter=name;show()}));
    }
    if(!workers)area.append(bar,filters);
    area.append(count,result);
    show();
    if(key) {
      area.scrollTop=offset;
      result.querySelector('[data-selected]')?.focus({preventScroll:true});
    }
  }
  if(demo) features=source.demo({el,button,icon,screenView,details,card,alert,reset,list});
  dialog.addEventListener('cancel',e=>{e.preventDefault(); if(!demo) close();else list()});
  function hidePanel(){if(document.hidden)close()}
  if(!demo) {
    document.addEventListener('visibilitychange',hidePanel);
    window.addEventListener('pagehide',close);
    window.addEventListener('popstate',close);
    window.addEventListener('hashchange',close);
  }
  window.addEventListener('resize',scale);
  scale();
  if(demo||source.arrived)open();
  if(embedded)return close;
}
const css=":host {\n  all: initial; --ink: #122e45; --navy:#102e48; --paper:#f0f4f7; --muted:#506479;\n  --line:#d5dfe6; --accent:#00665f; --green:#d8f3eb; --red:#ff8286;\n  color-scheme:light; font:16px/1.4 -apple-system,BlinkMacSystemFont,\"Segoe UI\",sans-serif;\n  color:var(--ink); text-align:left; direction:ltr;\n}\n*, *::before,*::after {box-sizing:border-box}\nbutton,input,textarea {font:inherit;color:inherit; border:0; border-radius:0; margin:0; padding:0;background:none}\nbutton {cursor:pointer;touch-action:manipulation;min-height:44px;font-weight:650}\nbutton:active {filter:brightness(.93)}\nbutton:disabled {background:#d9e3e7;color:#485d6d;cursor:default}\nbutton:focus-visible, input:focus-visible, textarea:focus-visible {outline:3px solid #2281c8; outline-offset:2px}\nheader button:focus-visible {outline-color:#fff;outline-offset:-3px}\nsvg {width:21px;height:21px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex:none}\n.launch {position:fixed;left:12px;bottom:calc(12px + env(safe-area-inset-bottom));z-index:2147483645;\n  background:var(--navy);color:white;padding:10px 16px;border:2px solid white;box-shadow:0 2px 6px #102e4826;border-radius:12px;zoom:var(--mag,1)}\n:host(:has(dialog[open])) .launch {display:none}\ndialog {padding:0;border:0;position:fixed;inset:0;margin:auto;max-height:none;max-width:none;overflow:hidden;\n  width:min(calc(var(--frameWidth,100vw) / var(--mag,1)),540px);height:min(calc(100vh / var(--mag,1)),960px);height:min(calc(var(--frameHeight,100dvh) / var(--mag,1)),960px);\n  color:var(--ink);background:var(--paper);zoom:var(--mag,1);font:inherit;overscroll-behavior:contain}\ndialog[open] {display:flex;flex-direction:column}\ndialog::backdrop {background:#102e4861}\nheader {flex:none;background:var(--navy);color:white;padding:calc(6px + env(safe-area-inset-top)) 16px 16px}\n.flex,.brand,.between,.plain,.search,.row,.person,.thread,nav,.tab,.filters,.time {display:flex;align-items:center}\n.flex {gap:8px;justify-content:space-between}\n.brand {font-size:19px;font-weight:750;letter-spacing:-.7px}\n.brand svg {color:var(--red);margin-right:6px;width:25px;height:25px}\n.brand span {color:#b4e8dd}\n.flag {font-size:12px;color:#c5f6ea;font-weight:600;white-space:nowrap;margin-right:auto}\n.plain {gap:5px;font-size:15px;justify-content:center;min-width:44px}\n.small {font-size:13px;font-weight:550;color:#e3eaf0}\nh1 {font-size:28px;line-height:1.16;letter-spacing:-.7px;outline:none;margin:5px 0 0;overflow-wrap:anywhere}\nh2 {font-size:20px;letter-spacing:-.4px;margin:20px 0 10px}\nmain {padding:16px 14px calc(18px + env(safe-area-inset-bottom));overflow-y:auto;overscroll-behavior:contain;flex:1;min-height:0;overflow-wrap:anywhere}\nmain:has(+nav) {padding-bottom:18px}\n.between {justify-content:space-between;gap:6px;flex-wrap:wrap}\n.info {margin:-8px 0 6px;font-size:13px;color:var(--muted)}\n.search,.lookup,textarea {width:100%;background:#fff;border:1px solid #c2d0db;border-radius:10px;padding:0 12px;min-height:46px}\n.search {gap:8px;color:var(--muted)}\n.search input {width:100%;min-width:0;color:var(--ink);height:44px}\n.search input:focus {outline:0}\n.search:focus-within {outline:2px solid #2281c8;outline-offset:1px}\n::placeholder {color:#5d7180;opacity:1}\n.filters {display:grid;grid-template-columns: .65fr 1.3fr 1.15fr;padding:3px;margin:12px 0 0;background:#dfe7ed;border-radius:10px}\n.filters:empty {display:none}\n.filters button {font-size:14px;font-weight:600;color:#445969;padding:0 3px;border-radius:8px}\n.filters button[aria-pressed=true] {background:white;color:var(--ink);box-shadow:0 1px 3px #102e4822}\n.caption {color:var(--muted);font-size:14px;font-weight:600;margin:14px 2px 10px}\n.row,.person,.thread,main>.card {background:white;width:100%;border:1px solid var(--line);border-radius:12px;text-align:left;padding:14px;margin:0 0 10px;gap:8px;font-weight:400}\n.row>svg,.person>svg,.thread>svg {margin-left:auto;color:#63788b;width:18px}\n.card,.lines {min-width:0;display:block;flex:1}\n.time {font-size:22px;gap:8px;line-height:1.2;font-weight:700;letter-spacing:-.5px;margin:5px 0 8px;flex-wrap:wrap;font-variant-numeric:tabular-nums}\n.customer,.meta {display:block}\n.customer {font-weight:650;font-size:16px}\n.date {font-size:14px;color:#40586b;font-weight:600}\n.meta {color:var(--muted);font-size:14px;line-height:1.4;margin-top:3px}\n.badge,.group {font-weight:650;font-size:12px;letter-spacing:0;padding:4px 8px;border-radius:6px;background:#ecf0f3;color:#4a6070}\n.yes {background:var(--green);color:#00604f}\n.group {background:#fff1ce;color:#774907}\n.loadingJob {padding:14px 15px;margin-top:8px;font-size:15px;font-weight:600;line-height:1.55;border-radius:10px;background:#dff2f0;color:#145850}\n.note {font-size:15px;color:#65420a;border-left:3px solid #c98100;padding:12px;background:#fff2cf;margin:4px 0 12px;border-radius:4px}\n.muted,.context {line-height:1.5;color:var(--muted);font-size:15px;margin:12px 0}\n.context {font-weight:600;margin:0}\n.primary,.secondary {width:100%;border-radius:10px;min-height:50px;padding:12px;background:var(--accent);color:white;margin:6px 0}\n.secondary {background:#fff;color:var(--accent);border:1px solid var(--accent)}\n.link {color:var(--accent);font-size:14px}\nnav {flex:none;justify-content:space-around;background:white;border-top:1px solid var(--line);padding-bottom:env(safe-area-inset-bottom)}\n.tab {color:#556879;position:relative;gap:8px;justify-content:center;min-height:58px;flex:1;font-size:15px}\n.tab[aria-current] {color:var(--accent)}\n.tab[aria-current]::before {position:absolute;content:\"\";height:3px;top:0;width:68px;background:currentColor}\n.people {margin-top:12px}\n.avatar {display:grid;place-items:center;min-width:44px;height:44px;background:#dfedf6;color:#244864;font-weight:700;border-radius:50%;font-size:15px}\n.person,.thread {gap:12px;padding:12px}\n.thread .meta {display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}\n.messages {display:flex;flex-direction:column;gap:12px;padding:8px 0}\n.bubble {padding:12px 14px;border:1px solid var(--line);background:white;max-width:90%;border-radius:12px 12px 12px 2px;align-self:start;white-space:pre-wrap}\n.bubble strong {font-size:13px;color:var(--muted);display:block;margin-bottom:4px}\n.own {border-color:#b5e3d8;background:var(--green);align-self:end;border-radius:12px 12px 2px}\n.own strong {color:#005647}\ntextarea {padding:12px;resize:vertical;display:block}\n@media(min-width:560px) and (pointer:fine) {\n  dialog {height:min(94dvh,920px);border-radius:18px;box-shadow:0 18px 56px #102e4830}\n  main {padding-inline:20px}\n  header {padding-inline:22px}\n}\n@media(hover:hover) {.row:hover,.person:hover,.thread:hover {border-color:var(--accent)}}\n@media(max-width:359px){\n  header {padding-inline:10px}\n  .brand {font-size:16px}\n  .brand svg {width:20px;margin-right:4px}\n  .flag,.small {font-size:11px}\n  main {padding-inline:10px}\n  .filters button {font-size:13px}\n  .row {gap:2px;padding:12px 10px}\n  .time {font-size:20px}\n}\n@media(max-height:500px){\n  header {padding-block:0 6px} h1 {font-size:20px;margin:0}\n  .tab {min-height:44px}\n}\n.check,.choice,summary {cursor:pointer;min-height:46px;display:flex;align-items:center;font-size:15px;gap:10px;padding:8px 10px;background:white;border-bottom:1px solid var(--line);line-height:1.35}\n.check input {accent-color:var(--accent);width:21px;height:21px;flex:none;cursor:pointer}\n.check:has(input:checked) {background:#e2f5ee}\n.fold,.preview,.choice {background:white;border-radius:10px;margin-bottom:8px;border:1px solid var(--line);overflow:hidden}\nsummary {font-weight:650;justify-content:space-between;border:0;padding:12px}\nsummary::after {content:\"+\";font-size:19px;color:var(--accent)}\n.fold[open] summary::after {content:\"−\"}\ndl {padding:0 12px 12px;margin:0}\ndt {margin-top:10px;font-size:13px;color:var(--muted)}\ndd {margin:2px 0}\n.preview {padding:14px;white-space:pre-wrap;overflow-wrap:anywhere;line-height:1.5}\n.preview strong {display:block;color:var(--accent);margin-bottom:6px}\n.actions {display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}\n.actions button {padding:7px 4px;min-height:44px;font-size:15px;margin:0 0 8px}\n.choice {width:100%;text-align:left;justify-content:space-between}\n.choice[aria-pressed=true] {border-color:var(--accent);background:var(--green);color:var(--accent)}\n.choice strong {font-variant-numeric:tabular-nums}\n.reminder {color:#783510;background:#fff0d6;padding:8px 10px;margin-bottom:10px;border-radius:6px;font-size:14px;font-weight:600}\n.worker {background:#fff;display:flex;align-items:stretch;border-radius:10px;margin-bottom:8px;border:1px solid var(--line);overflow:hidden}\n.worker .check {flex:none;width:46px;justify-content:center;border:none;padding:0}\n.worker .check span {position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)}\n.worker .person {min-width:0;gap:4px;flex:1;margin:0;padding:10px 10px 10px 2px;border:0}\n.worker .avatar {display:none}\n.worker .check:has(input:checked)+.person {background:#e2f5ee}\n.worker:focus-within {outline:2px solid #2281c8}\n.positive,.warn {font-size:13px;display:block;font-weight:600;margin-top:3px;color:var(--accent)}\n.warn {color:#9a370a}\n.cancelLink,.danger {min-height:48px;color:#a52a35;width:100%;margin:12px 0}\n.danger {background:#a52a35;color:white;border-radius:10px;padding:12px}\nselect.lookup {font:inherit;color:var(--ink);margin:8px 0}\n.stick {position:sticky;top:0;z-index:1;box-shadow:0 0 0 6px var(--paper)}\n.selection:not(:empty) {position:sticky;bottom:0;background:#fff;box-shadow:0 0 0 6px var(--paper),0 -6px 12px #11284025;border-radius:10px;padding:6px 8px;display:flex;gap:6px;flex-wrap:wrap;align-items:center}\n.selection .primary {flex:1;font-size:15px;margin:0}\n.selection .warn {width:100%}\n.selection .link {min-width:56px}\n.selection .primary,.selection .link {padding:6px}\nmain:has(.selection:not(:empty)) {scroll-padding-bottom:118px}\n@media(max-width:359px){.actions button,.selection .primary {font-size:14px}}\n.days,.dayFilters {display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:5px}\n[hidden] {display:none!important}\n.dayNav {display:grid;grid-template-columns:46px minmax(0,1fr) 46px;gap:7px;margin:0 0 10px}\n.dayNav button:not(.selectDay) {font-size:26px;line-height:1}\n.dayNav .selectDay {font-size:15px}\n.dayFilters {margin:10px 0 2px}\n.dayFilters .plainDay {display:flex;align-items:center;justify-content:center;gap:4px;padding:4px;font-size:12px;line-height:1.15}\n.dayCount {min-width:17px;border-radius:6px;padding:3px;background:#e6eff3;color:#193e59;font-variant-numeric:tabular-nums}\n.dayFilters .plainDay[aria-pressed=true] b {background:#fff;color:#005649}\n.dayFilters .overdue[aria-pressed=false] {color:#96331a;border-color:#ffc4a4;background:#fff2e8}\n.dayFilters .overdue[aria-pressed=false] b {color:#872e0a;background:#ffdbc8}\n.priorityChoice {font-size:14px;color:var(--accent);padding:4px 8px}\n.priorityChoice::before {content:'○';padding-right:6px}\n.priorityChoice[aria-pressed=true]::before {content:'✓'}\n.priorityChoice[aria-pressed=true] {background:var(--green);border-radius:8px}\n.priorityChoice:not([hidden])+.people .caption {margin-top:4px}\n.event .reminder {margin-top:8px}\n.plainDay {padding:6px 2px;font-size:13px;border:1px solid var(--line);border-radius:8px;background:#fff;overflow-wrap:anywhere}\n.plainDay[aria-pressed=true] {background:var(--accent);border-color:var(--accent);color:white}\n.plainDay:disabled {background:#dce4e9;color:#465c71}\n.notice {padding:10px;font-size:14px;color:var(--muted);margin:0}\n.event {background:white;padding:14px;border:1px solid var(--line);border-radius:12px;margin:10px 0}\n.chips {display:flex;flex-wrap:wrap;gap:6px;margin-bottom:6px}\n.chips:empty {display:none}\n.category {padding:8px 12px;border-top:1px solid var(--line);font-size:15px}\n.category.active {background:var(--green);font-weight:700}\n.chooseTab,.jumpRow,.jump {display:flex;align-items:center;justify-content:space-between;color:var(--accent);gap:8px}\n.chooseTab {text-align:left;width:100%}\n.chooseTab svg,.jump svg {width:17px}\n.shiftWithLink {background:white;border:1px solid var(--line);border-radius:12px;overflow:hidden;margin-bottom:10px}\n.interestJump {display:inline-flex;align-items:center;gap:6px;border-radius:9px;padding:8px 10px;background:#08734e;color:white;font-size:14px;min-height:44px}\n.interestJump svg {width:16px;height:16px}\n.interestPerson {display:flex;align-items:center;gap:12px;padding:16px 14px;background:white;border-radius:12px;border:1px solid var(--line);margin:0 0 10px}\n.interestPerson svg {color:var(--accent);width:38px;height:38px;padding:8px;border-radius:50%;background:var(--green)}\n.shiftWithLink > .between {padding:9px 13px 0}\n.shiftWithLink > .between + .row {padding-top:0}\n.shiftWithLink .row {border:0;margin:0;padding:13px 13px 9px}\n.jumpRow {margin:0 13px;border-top:1px solid #e3eaee}\n.jumpRow .meta {font-size:13px;margin:0}\n.jump {font-size:15px;justify-content:flex-end;min-width:50%}\n.extraChoices {grid-template-columns:repeat(6,minmax(0,1fr));gap:2px}\n.extraChoices button {grid-column:span 2;font-size:13px}\n.extraChoices button:nth-child(n+4) {grid-column:span 3}\n@media (max-width:370px){.extraChoices button{font-size:12px}}\n.shiftWithLink:focus-within {outline:2px solid #2281c8}\n.optionBox {margin:8px 0}\n.options {display:grid;grid-template-columns:minmax(0,1.3fr) minmax(0,1fr);gap:10px;padding:4px 12px 12px;align-items:end}\n.options label {font-size:14px;color:var(--muted);font-weight:600;min-width:0}\n.options select.lookup,.options input.lookup {font-size:16px;margin:4px 0 0;padding:4px 6px;min-width:0;max-width:100%;color:var(--ink);font-weight:400}\n.dayFilters .meta {font-size:13px;align-self:center}\n.event {overflow-wrap:anywhere}\n.calendarDate {height:44px;min-width:0;width:146px;padding:4px 6px;border:1px solid var(--line);border-radius:8px;background:white;color:var(--ink)}\n.calendarDate + button {padding:4px 7px;border-radius:8px}\n.calendarDate + button:disabled {background:none;color:#687b8c}\n.calendarDate + button:not(:disabled) {background:var(--accent);color:white}\nmain > .meta + .customer {margin-top:5px}\nmain > .between:has(.calendarDate) {margin:6px 0}\n.markImportant {color:#8e1623;background:#ffeaec;border-radius:6px;padding:4px 8px;font-size:12px;font-weight:650}\n.bodytext {white-space:pre-wrap;overflow-wrap:anywhere;margin:10px 0;line-height:1.55}\n.reply {margin-top:12px;border-left:3px solid #aacbc6;padding:6px 0 0 12px}\n.reply .bodytext {font-size:15px}\n.dayFilters+.fold summary {font-size:14px;color:var(--muted);padding:8px 12px}\n@media(max-width:360px){.dayFilters{grid-template-columns:repeat(2,minmax(0,1fr))}}";
// An invitation for this tab only. It never contains an account, a shift or a SharePoint document.
const invitationKey='acMobileOnce';
function tabCall(run){
  return new Promise((resolve,reject)=>{
    const timer=setTimeout(()=>reject(Error('tab')),1400);
    const done=value=>{clearTimeout(timer);resolve(value)};
    try{run(done)}catch{clearTimeout(timer);reject(Error('tab'))}
  });
}
async function tabState(){
  if(typeof GM_getTab!=='function'||typeof GM_saveTab!=='function')throw Error('tab');
  const current=await tabCall(done=>GM_getTab(done));
  if(!current||typeof current!=='object'||Array.isArray(current))throw Error('tab');
  return {...current};
}
async function putTab(state){
  // Some managers finish the write without calling the optional callback.
  await tabCall(done=>{
    const timer=setTimeout(done,210);
    GM_saveTab(state,()=>{clearTimeout(timer);done()});
  });
  const result=await tabState(),expected=state[invitationKey],actual=result[invitationKey];
  if(expected ? actual?.code!==expected.code||actual?.expires!==expected.expires : Object.hasOwn(result,invitationKey))throw Error('tab');
}
async function invite(){
  try{
    const tab=await tabState();
    const code=Array.from(crypto.getRandomValues(new Uint8Array(16)),b=>b.toString(16).padStart(2,'0')).join('');
    tab[invitationKey]={code,expires:Date.now()+120000};
    await putTab(tab);
    return '#ac-mobil-overlevering-'+code;
  }catch{return ''}
}
async function redeem(code){
  try{
    const tab=await tabState(),stored=tab[invitationKey];
    if(!stored||stored.code!==code)return false;
    delete tab[invitationKey];
    await putTab(tab);
    const left=stored.expires-Date.now();
    return Number.isSafeInteger(stored.expires)&&left>0&&left<=120000;
  }catch{return false}
}
// Optional direct view. The only other route is the user's explicit SharePoint button.
const loginField='input[type="password"]';
function officePage(){
  if(window.top!==window.self||document.hidden||location.href!==initialUrl||
     location.origin!==officeOrigin||document.querySelector(loginField))return false;
  return rightPage()||(!location.search&&['/','/index.php'].includes(location.pathname)&&
     Boolean(document.querySelector('#aktivitet_idag, #themaincontent .dashboard_content_inner')));
}
function allowedRead(target){
  const prefix=workSite+'/_api/web/';
  if(target===prefix+'currentuser?$select=Id,Title,PrincipalType')return true;
  const list=prefix+"lists/getbytitle('TemponizerOverlevering')/";
  if(target===list+"fields/getbyinternalnameortitle('Title')?$select=EnforceUniqueValues,Indexed"||
     target===list+"fields/getbyinternalnameortitle('Notat')?$select=TypeAsString,RichText,AppendOnly")return true;
  if(!target.startsWith(list+'items?'))return false;
  const query=target.slice((list+'items?').length);
  const match=/^\$select=Id,Title(?:,Notat)?&\$orderby=Title%20desc&\$top=(2|50)&\$filter=Title%20(eq|lt)%20'(\d{4}-\d{2}-\d{2})'$/.exec(query);
  return Boolean(match&&(match[1]==='2'?match[2]==='eq':match[2]==='lt'));
}
function directRead(target,signal,active){
  return new Promise((resolve,reject)=>{
    if(!officePage()||!active()||signal.aborted||!allowedRead(target))return reject(Error('context'));
    if(typeof GM_xmlhttpRequest!=='function')return reject(Error('extension'));
    let settled=false,request;
    function finish(error,value){
      if(settled)return;
      settled=true;
      signal.removeEventListener('abort',cancel);
      if(error)reject(Error(error));else resolve(value);
    }
    function cancel(){
      finish('cancelled');
      try{request?.abort()}catch{}
    }
    function receive(r){
      if(settled)return;
      if(signal.aborted||!active()||!officePage())return cancel();
      try{
        if(r.status===401||r.status===403)return finish('denied');
        if(r.status===429||r.status===503)return finish('busy');
        if(r.status!==200||r.redirected||typeof r.finalUrl!=='string'||!r.finalUrl||
           new URL(r.finalUrl).href!==new URL(target).href)return finish('address');
        const headers=new Headers();
        if(typeof r.responseHeaders!=='string')return finish('headers');
        for(const raw of r.responseHeaders.split(/\r?\n/)){
          const i=raw.indexOf(':');
          if(i<=0)continue;
          const name=raw.slice(0,i).trim().toLowerCase();
          if(!['content-range','content-type','date','location'].includes(name))continue;
          if(headers.has(name))return finish('headers');
          headers.set(name,raw.slice(i+1).trim());
        }
        if(headers.has('content-range')||headers.has('location'))return finish('headers');
        if(!/^application\/json\b/i.test(headers.get('content-type')||''))return finish('format');
        if(target.includes('/currentuser?')&&!Number.isFinite(Date.parse(headers.get('date')||'')))return finish('date');
        if(typeof r.responseText!=='string')return finish('format');
        const payload=JSON.parse(r.responseText);
        finish('',{status:200,url:new URL(target).href,redirected:false,headers,json:async()=>payload});
      }catch{finish('format')}
    }
    signal.addEventListener('abort',cancel,{once:true});
    try{
      request=GM_xmlhttpRequest({
        method:'GET',url:target,redirect:'error',nocache:true,
        headers:{Accept:'application/json;odata=verbose'},
        onload:receive,onerror:()=>finish('connection'),ontimeout:()=>finish('time'),
        onabort:()=>finish('cancelled')
      });
    }catch{finish('extension')}
  });
}
let handoverWorkDayFormatter;
  function handoverWorkDate(time) {

    handoverWorkDayFormatter ??= new Intl.DateTimeFormat('sv-SE',{timeZone:'Europe/Copenhagen'});
    return handoverWorkDayFormatter.format(new Date(time).getTime()-3600000);
  }
  function handoverFormatRanges(text, format, maxMask=15) {
    return handoverRanges(text, format, mask=>Number.isSafeInteger(mask) && mask>=1 && mask<=maxMask, true);
  }

  function handoverMentionRanges(text, mentions) {
    return handoverRanges(text, mentions, (id,start,end)=>{
      if (typeof id!=='string' || !/^[1-9]\d{0,11}$/.test(id) || end-start>150) return false;
      const name=text.slice(start,end);
      return name===name.trim() && /\p{L}/u.test(name) && !/[<>\p{Cc}\p{Cf}\p{Cs}\p{Zl}\p{Zp}]/u.test(name);
    }, false);
  }

  function handoverRanges(text, entries, accepts, merge) {
    function invalid() {
      throw Object.assign(new Error('Ugyldig tekstformatering.'), { code: 'HANDOVER_INVALID' });
    }
    function element(array, index) {
      const property = Object.getOwnPropertyDescriptor(array, index);
      if (!property || !Object.hasOwn(property, 'value')) invalid();
      return property.value;
    }
    if (typeof text !== 'string') invalid();
    if (entries === undefined) return [];
    if (!Array.isArray(entries) || entries.length > text.length || Reflect.ownKeys(entries).length !== entries.length + 1) invalid();
    const ranges = [];
    for (let i = 0; i < entries.length; i++) {
      const tuple = element(entries, i);
      if (!Array.isArray(tuple) || tuple.length !== 3 || Reflect.ownKeys(tuple).length !== 4) invalid();
      const start = element(tuple, 0), end = element(tuple, 1), value = element(tuple, 2);
      const previous = ranges[ranges.length - 1];
      if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || start >= end || end > text.length
        || (previous && start < previous[1]) || !accepts(value,start,end)) invalid();

      if (text.codePointAt(start - 1) > 0xffff || text.codePointAt(end - 1) > 0xffff) invalid();
      if (merge && previous && start === previous[1] && value === previous[2]) previous[1] = end;
      else ranges.push([start, end, value]);
    }
    return ranges;
  }
  function createDayReader() {
    const states=['open','outlook','sent'];
    const failure=()=>new Error('invalid');
    function requireValid(condition) {
      if (!condition) throw failure('HANDOVER_INVALID');
    }

    function validDate(value) {
      if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
      const stamp = Date.parse(value + 'T00:00:00Z');
      return Number.isFinite(stamp) && new Date(stamp).toISOString().slice(0, 10) === value;
    }

    function validTime(value) {
      return typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{1,7})?Z$/.test(value)
        && validDate(value.slice(0, 10)) && Number.isFinite(Date.parse(value));
    }

    function validText(value, maxLength) {
      return typeof value === 'string' && value.trim().length > 0 && value.length <= maxLength
        && !/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value);
    }

    function validId(value) {
      return typeof value === 'string' && /^[a-zA-Z0-9][a-zA-Z0-9_-]{0,95}$/.test(value);
    }

    function positiveId(value) { return Number.isSafeInteger(value) && value > 0; }

    function ownRanges(record, key) {
      const property = Object.getOwnPropertyDescriptor(record, key);
      if (!property) {
        requireValid(!(key in record));
        return undefined;
      }
      requireValid(Object.hasOwn(property, 'value'));
      return property.value;
    }

    const formatOf=(record,text)=>handoverFormatRanges(text,ownRanges(record,'format'));
    const mentionsOf=(record,text)=>handoverMentionRanges(text,ownRanges(record,'mentions'));

    function empty(date) { return { schema: 1, date, state: 'open', notes: [], delivery: null }; }

    function validEdit(note,date) {
      return validId(note.editId) && validTime(note.editedAt) && validDate(note.editedOn) && note.editedOn<=date;
    }

    function replaceContent(note,edit) {
      const {format,mentions,...prior}=note;
      return {...prior,text:edit.text,editId:edit.editId,editedAt:edit.editedAt,editedOn:edit.editedOn,
        ...(edit.format?.length?{format:edit.format}:{}),...(edit.mentions?.length?{mentions:edit.mentions}:{})};
    }

    const taskActions=['take','release','finish','reopen','remind','cancelReminder'];
    function checkTasks(changes,date) {
      requireValid(Array.isArray(changes));
      const roots=new Set(),versions=new Set();
      for (const entry of changes) {
        requireValid(entry && validId(entry.id) && !roots.has(entry.id));
        const t=entry.task;
        requireValid(t && validId(t.id) && !versions.has(t.id) && taskActions.includes(t.action) && positiveId(t.byId));
        roots.add(entry.id);versions.add(t.id);
        requireValid((t.ownerId===undefined && t.ownerName===undefined) ||
          (positiveId(t.ownerId) && validText(t.ownerName,255)));
        requireValid(t.action==='finish' ? validTime(t.finishedAt) && validText(t.finishedBy,255) &&
          handoverWorkDate(t.finishedAt)===date : t.finishedAt===undefined && t.finishedBy===undefined);
        requireValid((t.remindAt===undefined && t.reminderId===undefined && t.reminderById===undefined) ||
          (!t.finishedAt && validTime(t.remindAt) && validId(t.reminderId) && positiveId(t.reminderById)));
        requireValid(t.holdForReminder===undefined || t.holdForReminder===true);
        if (t.action==='take') requireValid(t.ownerId===t.byId);
        if (t.action==='release') requireValid(t.ownerId===undefined);
        if (t.action==='remind') requireValid(t.reminderId===t.id && t.reminderById===t.byId);
        if (t.action==='cancelReminder') requireValid(t.remindAt===undefined);
      }
    }

    function checked(document, date) {
      requireValid(document && document.schema === 1 && validDate(date) && document.date === date
        && states.includes(document.state) && Array.isArray(document.notes));
      const removals = document.removedNotes;
      if (removals !== undefined) requireValid(Array.isArray(removals));
      const removedIds = new Set();
      for (const removal of removals || []) {
        requireValid(removal && Array.isArray(removal.replies) && positiveId(removal.byId) && validTime(removal.at)
          && (removal.carryStop===undefined || removal.carryStop===true));
        for (const id of [removal.id, ...removal.replies]) {
          requireValid(validId(id) && !removedIds.has(id));
          removedIds.add(id);
        }
      }
      const ids = new Set();
      if (document.taskChanges!==undefined) checkTasks(document.taskChanges,date);
      const seen = document.carryAcknowledgments;
      const extra = document.carryExtra;
      if (extra!==undefined) requireValid(Array.isArray(extra));
      if (seen!==undefined) requireValid(Array.isArray(seen));
      const seenSlots=new Map(), seenAccounts=new Map();
      for (const ledger of [seen,extra]) {
        const batch=new Set();
        for (const ack of ledger || []) {
          requireValid(ack && validId(ack.id) && validText(ack.reader,255) && positiveId(ack.byId) && validTime(ack.at)
            && (ack.forEdit===undefined || validId(ack.forEdit))
            && (ack.keepUntilRemoved===undefined || ack.keepUntilRemoved===true));
          const slot=ack.id+':'+ack.reader, account=ack.id+':'+ack.byId;

          requireValid(!batch.has(slot) && (!seenSlots.has(slot) || seenSlots.get(slot)===account)
            && (!seenAccounts.has(account) || seenAccounts.get(account)===slot));
          seenSlots.set(slot,account);seenAccounts.set(account,slot);batch.add(slot);
        }
      }
      for (const note of document.notes) {
        requireValid(note && validId(note.id) && !ids.has(note.id) && validText(note.text, 12000)
          && positiveId(note.authorId) && validText(note.author, 255) && validText(note.initials, 12)
          && validTime(note.createdAt) && typeof note.important === 'boolean' && note.task===undefined
          && (note.replyTo === null || ids.has(note.replyTo) || removedIds.has(note.replyTo)));
        requireValid((note.carryForward===undefined || (note.carryForward===true && note.replyTo===null))
          && ((note.editId===undefined && note.editedOn===undefined && note.editedAt===undefined) || validEdit(note,date))
          && (note.keepUntilRemoved===undefined || (note.keepUntilRemoved===true && note.carryForward===true))
          && (note.carryFrom===undefined || (validDate(note.carryFrom) && note.carryFrom<=date))
          && (note.carrySeen===undefined || (note.carryForward && Array.isArray(note.carrySeen)
            && note.carrySeen.length<=6 && note.carrySeen.every(name=>validText(name,255)) && new Set(note.carrySeen).size===note.carrySeen.length)));
        formatOf(note, note.text);
        mentionsOf(note, note.text);
        ids.add(note.id);
      }

      if (document.carryEdits!==undefined) {
        requireValid(Array.isArray(document.carryEdits));
        const byId=new Map();
        for (const edit of document.carryEdits) {
          requireValid(edit && validId(edit.id) && !byId.has(edit.id) && positiveId(edit.authorId)
            && validEdit(edit,date) && edit.editedOn===date && validText(edit.text,12000));
          formatOf(edit,edit.text);mentionsOf(edit,edit.text);
          byId.set(edit.id,edit);
        }
        document={...document,notes:document.notes.map(n=>{
          const edit=byId.get(n.id);
          if (!edit) return n;
          requireValid(n.authorId===edit.authorId && n.carryFrom && n.carryFrom<date);
          return replaceContent(n,edit);
        })};
      }
      if (document.savedMail!==undefined) {
        const saved=document.savedMail;
        requireValid(saved && validId(saved.id) && validText(saved.body,48000) && validText(saved.subject,255)
          && !/[\r\n]/.test(saved.subject) && positiveId(saved.authorId) && validText(saved.author,255)
          && validTime(saved.savedAt) && Array.isArray(saved.noteIds) && saved.noteIds.every(validId)
          && new Set(saved.noteIds).size===saved.noteIds.length);
        if (saved.noteEdits!==undefined) {
          requireValid(Array.isArray(saved.noteEdits) && saved.noteEdits.every(pair=>Array.isArray(pair)
            && pair.length===2 && saved.noteIds.includes(pair[0]) && validId(pair[1]))
            && new Set(saved.noteEdits.map(pair=>pair[0])).size===saved.noteEdits.length);
        }
        handoverFormatRanges(saved.body,saved.format,63);
        mentionsOf(saved,saved.body);
      }
      const cancellations = document.outlookCancellations;
      if (cancellations !== undefined) requireValid(Array.isArray(cancellations));
      const cancelledIds = new Set();
      for (const entry of cancellations || []) {
        requireValid(entry && validId(entry.id) && !cancelledIds.has(entry.id) && positiveId(entry.byId) && validTime(entry.at));
        cancelledIds.add(entry.id);
      }
      const delivery = document.delivery;
      if (document.state === 'open') {
        requireValid(delivery === null);
      } else {
        requireValid(delivery && validId(delivery.id) && validText(delivery.subject, 255)
          && !/[\r\n]/.test(delivery.subject) && validText(delivery.body, 48000)
          && positiveId(delivery.requestedById) && validText(delivery.requestedBy, 255) && validTime(delivery.requestedAt));
        requireValid(!cancelledIds.has(delivery.id) && delivery.source === 'manual-outlook');
        formatOf(delivery, delivery.body);
        if (document.state === 'sent') requireValid(delivery.receipt === 'manual-outlook' && validTime(delivery.finishedAt));
        else requireValid(delivery.receipt === null && delivery.finishedAt === null);
      }

      if (document.notes.some(note => removedIds.has(note.id) || removedIds.has(note.replyTo))) {
        return { ...document, notes: document.notes.filter(note => !removedIds.has(note.id))
          .map(note => removedIds.has(note.replyTo) ? { ...note, replyTo: null } : note) };
      }
      return document;
    }

    function view(row) {
      const day = row.document;
      const closed = day.state === 'sent';
      const tasks=row.tasks || new Map((day.taskChanges || []).map(({id,task})=>[id,task]));
      const notes=tasks.size ? day.notes.map(n=>!n.replyTo && tasks.has(n.id)?{...n,task:tasks.get(n.id)}:n) : day.notes;
      return { ...day, notes, revision: row.revision ?? row.etag, closed, closedAt: closed ? day.delivery.finishedAt : null,
        closedBy: closed ? day.delivery.requestedBy : null };
    }
    function complete(note,series) {
      if (!note.important && (note.keepUntilRemoved || (series && [...series.values()].some(a=>a.keepUntilRemoved)))) return false;
      return series?.size===6 || (series?.size===5 && [...series.values()].every(a=>!a.extra && !a.six));
    }

    function holdsReminder(task) {
      return task?.holdForReminder===true && !!task.remindAt;
    }
    function receipts(day) {
      return [...(day.carryExtra||[]).map(a=>({...a,extra:true})),...(day.carryAcknowledgments||[])];
    }

    function references(day) {
      return day.notes.filter(n=>n.carryFrom && n.carryFrom<day.date).map(({id,carryFrom})=>({id,carryFrom}));
    }
    function carryChanges(day) {
      const members=new Set(), notes=[];
      for (const note of day.notes) {
        if (!note.carryForward && !members.has(note.replyTo)) continue;
        members.add(note.id);
        if (!note.carryFrom || note.carryFrom===day.date || note.editedOn===day.date)
          notes.push({...note,carryFrom:note.carryFrom||day.date});
      }
      const tasks=(day.taskChanges||[]).filter(t=>members.has(t.id));
      return {references:references(day),notes,tasks,removed:day.removedNotes || [],seen:receipts(day)};
    }
    function recordSeen(slots,ledger,required) {
      for (const ack of ledger) {
        if (ack.forEdit!==required.get(ack.id)) continue;
        if (!slots.has(ack.id)) slots.set(ack.id,new Map());
        const series=slots.get(ack.id);
        if (series.has(ack.reader)) requireValid(series.get(ack.reader).byId===ack.byId);
        else {
          requireValid(!Array.from(series.values()).some(existing=>existing.byId===ack.byId));
          requireValid(series.size<6);
          series.set(ack.reader,ack);
        }
      }
    }
    function merge(day,history,archive) {
      const date=day.date;
      const active=new Map(), slots=new Map(), stopped=new Set(), uncertain=new Set();
      const tasks=new Map(),heldReminders=new Set();
      function applyTasks(entries,source) {
        for (const {id,task,finished,remindAt,held} of entries) {
          if (!active.has(id)) continue;
          requireValid(!active.get(id).replyTo);
          if (source!==date && (finished || task?.finishedAt)) stopped.add(id);

          if (task ? holdsReminder(task) : held) heldReminders.add(id);
          else heldReminders.delete(id);
          if (task) tasks.set(id,task);

          else tasks.delete(id);
        }
      }
      const required=new Map(),editions=new Map();
      function include(note,source) {
        if (note.carryFrom && note.carryFrom!==source && note.editedOn!==source) return;
        if (stopped.has(note.id) || stopped.has(note.replyTo)) return;
        if (note.replyTo && !active.has(note.replyTo)) return;
        const prior=active.get(note.id);
        if (note.carryFrom && note.carryFrom!==source) {
          requireValid(prior && prior.authorId===note.authorId && prior.replyTo===note.replyTo
            && prior.carryFrom===note.carryFrom && prior.important===note.important && prior.carryForward===note.carryForward);
        } else requireValid(!prior);
        if (note.editId) {
          editions.set(note.id,note.editId);
          if (note.important && note.carryForward) {
            required.set(note.id,note.editId);
            slots.delete(note.id);
          }
        }
        active.set(note.id,note);
      }
      function applyStops(removed,historyOnly) {
        for (const removal of removed) {
          if (historyOnly && !removal.carryStop && !active.has(removal.id)) continue;
          for (const id of [removal.id,...removal.replies]) stopped.add(id);
        }
        for (const [id,note] of active) {
          // Kun pc'en kender den autoriserede læserkreds. Bevar mulige afslutninger under Tjek Set.
          if(note.carryForward && !tasks.get(id)?.finishedAt && !heldReminders.has(id)
             && (historyOnly || !archive || uncertain.has(id)) && complete(note,slots.get(id))) uncertain.add(id);
          else uncertain.delete(id);
          if (stopped.has(id) || stopped.has(note.replyTo)) {
            active.delete(id);stopped.add(id);
            tasks.delete(id);
          }
        }
      }
      function checkLinks(links) {
        for(const {id,carryFrom} of links)
          requireValid(stopped.has(id) || active.get(id)?.carryFrom===carryFrom);
      }
      for (const change of history.reverse()) {
        checkLinks(change.references);
        for (const note of change.notes) include(note,change.date);
        applyTasks(change.tasks,change.date);
        recordSeen(slots,change.seen,required);applyStops(change.removed,true);
      }

      checkLinks(references(day));
      for (const note of day.notes) include(note,date);
      applyTasks(day.taskChanges || [],date);
      recordSeen(slots,receipts(day),required);
      applyStops(day.removedNotes || [],false);
      const notes=Array.from(active.values(),note=>note.carryForward
        ? {...note,reviewReceipts:uncertain.has(note.id),carrySeen:[...(slots.get(note.id)?.keys()||[])]} : note);
      return view({document:{...day,notes},tasks});
    }
    return {checked,empty,view,merge,carryChanges,validDate};
  }
const workSite='https://vipvikaraps.sharepoint.com/sites/Vikarkonsulenter';
const freeList='https://ajourcare.temponizer.dk/index.php?page=freevagter';
function atWorkSite(){
  if(window.top!==window.self)return false;
  const u=new URL(location.href);
  if(u.origin!==new URL(workSite).origin)return false;
  return /^\/sites\/Vikarkonsulenter(?:\/|\/SitePages\/[^/]*\.aspx|\/Lists\/TemponizerOverlevering\/AllItems\.aspx)?$/i.test(u.pathname);
}
async function loadDay(signal,requested,previous,progress,inside){
  const active=inside||atWorkSite;
  const context=()=>active()&&!document.hidden&&!signal.aborted;
  progress('Arbejdskonto');
  const valid=condition=>{if(!condition)throw Error('invalid')};
  const source=createDayReader();
  const api=workSite+'/_api/web/';
  const list="lists/getbytitle('TemponizerOverlevering')/";
  const where=list+'items?';
  const dateField=list+"fields/getbyinternalnameortitle('Title')?$select=EnforceUniqueValues,Indexed";
  const noteField=list+"fields/getbyinternalnameortitle('Notat')?$select=TypeAsString,RichText,AppendOnly";
  async function get(suffix){
    valid(context() && (suffix===dateField||suffix===noteField||suffix.startsWith(where)||suffix==='currentuser?$select=Id,Title,PrincipalType'));
    const target=api+suffix;
    if(!inside)valid(atWorkSite() && !signal.aborted);
    const r=inside?await directRead(target,signal,inside):await fetch(target,{method:'GET',mode:'same-origin',credentials:'same-origin',redirect:'error',
      cache:'no-store',signal,headers:{Accept:'application/json;odata=verbose'}});
    if([401,403].includes(r.status))throw Error('denied');
    if([429,503].includes(r.status))throw Error('busy');
    valid(r.status===200 && !r.headers.has('content-range') && !r.redirected && r.url===new URL(target).href && context() &&
      /^application\/json\b/i.test(r.headers.get('content-type')||''));
    const json=await r.json();
    valid(json?.d && Object.keys(json).length===1 && !signal.aborted);
    return {value:json.d,stamp:Date.parse(r.headers.get('date')||'')};
  }
  async function identity(){
    const {value:v,stamp}=await get('currentuser?$select=Id,Title,PrincipalType');
    valid(Number.isSafeInteger(v.Id)&&v.Id>0&&v.PrincipalType===1&&typeof v.Title==='string'&&v.Title.trim()&&Number.isFinite(stamp));
    const workday=handoverWorkDate(stamp);
    valid(source.validDate(workday));
    return {id:v.Id,name:v.Title.trim(),workday,stamp};
  }
  const who=await identity();
  if(previous&&(previous.id!==who.id||previous.name!==who.name))throw Error('switch');
  const date=requested||who.workday;
  valid(source.validDate(date)&&date<=who.workday);
  progress('SharePoint-listen');
  const title=(await get(dateField)).value;
  valid(title.EnforceUniqueValues===true&&title.Indexed===true);
  const note=(await get(noteField)).value;
  valid(note.TypeAsString==='Note'&&note.RichText===false&&note.AppendOnly===false);
  async function rows(filter,top,meta=false){
    const args=where+'$select=Id,Title'+(meta?'':',Notat')+'&$orderby=Title%20desc&$top='+top+'&$filter='+encodeURIComponent(filter);
    const {value:page}=await get(args);
    const values=page.results;
    valid(Array.isArray(values)&&values.length<=top&&!('value' in page));
    for(const key of ['__count','@odata.count','odata.count'])if(Object.hasOwn(page,key))valid(Number(page[key])===values.length);
    const more=['__next','odata.nextLink','@odata.nextLink'].some(k=>Object.hasOwn(page,k));
    if(more)valid(top===50&&values.length===50);
    const entries=values.map(v=>{
      const tag=v?.__metadata?.etag;
      valid(Number.isSafeInteger(v.Id)&&v.Id>0&&source.validDate(v.Title)&&typeof tag==='string'&&/^(?:W\/)?"[^"\r\n]+"$/.test(tag));
      return {id:v.Id,date:v.Title,tag,day:meta?null:source.checked(JSON.parse(v.Notat),v.Title)};
    });
    return {entries,more};
  }
  const todayFilter="Title eq '"+date+"'";
  progress('Dagsnoter');
  const {entries:today}=await rows(todayFilter,2);
  valid(today.length<=1&&today.every(r=>r.date===date));
  const day=today[0]?.day||source.empty(date);
  const history=[],versions=[],ids=new Set(today.map(r=>r.id));
  const same=(a,b)=>a.length===b.length && a.every((r,i)=>r.id===b[i].id&&r.tag===b[i].tag&&r.date===b[i].date);
  if(day.state==='open'){
    progress('Videreførte hændelser');
    let cursor=date;
    for(;;){
      valid(versions.length<100);
      const filter="Title lt '"+cursor+"'";
      const {entries:chunk,more}=await rows(filter,50);
      if(versions.at(-1)?.more)valid(chunk.length>0);
      versions.push({filter,more,entries:chunk.map(({id,date,tag})=>({id,date,tag}))});
      for(const r of chunk){
        valid(r.date<cursor&&!ids.has(r.id));
        ids.add(r.id);cursor=r.date;
        const delta=source.carryChanges(r.day);
        if(delta.references.length||delta.notes.length||delta.seen.length||delta.removed.length||delta.tasks.length)history.push({...delta,date:r.date});
      }
      if(chunk.length<50)break;
    }
  }
  progress('Kontrol af ændringer');
  for(const v of versions){
    const confirm=await rows(v.filter,50,true);
    if(v.more!==confirm.more||!same(v.entries,confirm.entries))throw Error('changed');
  }
  if(!same(today,(await rows(todayFilter,2,true)).entries))throw Error('changed');
  progress('Kontrol af arbejdskonto');
  const after=await identity();
  if(who.id!==after.id||who.name!==after.name||who.workday!==after.workday)throw Error('switch');
  valid(context());
  progress('Sammenhæng i historikken');
  const result=day.state==='open'?source.merge(day,history,date<who.workday):source.view({document:day});
  const parents=new Set(result.notes.filter(n=>!n.replyTo).map(n=>n.id));
  for(const n of result.notes)if(n.replyTo){
    let curr=n,depth=0;
    while(curr.replyTo){valid(++depth<=result.notes.length);curr=result.notes.find(p=>p.id===curr.replyTo);valid(curr)}
    valid(parents.has(curr.id));
  }
  return {day:result,who:after,stored:today.length===1};
}
function handoverPanel({el,button,screenView,alert,dialog,close,inside}){
  let pending=null,shown=null,filter='Åbne',query='',life,accountLock=null,importantOnly=false;
  const stamp=t=>new Date(t).toLocaleString('da-DK',{timeZone:'Europe/Copenhagen',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit'});
  const dk=d=>d.split('-').reverse().join('.');
  const plus=(d,step)=>new Date(Date.parse(d+'T12:00:00Z')+step*86400000).toISOString().slice(0,10);
  const end=(resetAccount=true)=>{
    if(resetAccount)accountLock=null;
    pending?.abort();pending=null;clearTimeout(life);
    shown=null;filter='Åbne';query='';importantOnly=false;
  };
  function textOf(n){
    const value=el('div','bodytext');
    let offset=0;
    for(const [a,b,mask] of n.format||[]){
      value.append(document.createTextNode(n.text.slice(offset,a)));
      const span=el('span','',n.text.slice(a,b));
      if(mask&1)span.style.fontWeight='700';
      if(mask&2)span.style.fontStyle='italic';
      if(mask&4)span.style.color='#075094';
      if(mask&8)span.style.backgroundColor='#fff0a1';
      value.append(span);offset=b;
    }
    value.append(document.createTextNode(n.text.slice(offset)));
    return value;
  }
  async function load(date){
    const keep=shown&&(!date?shown.day.date===shown.who.workday:shown.day.date===date)
      ? {filter,query,importantOnly,day:shown.day.date}:null;
    end(false);
    const area=screenView('Overlevering');
    const info=alert('Henter arbejdsdag og videreførte hændelser fra SharePoint …');
    area.append(info);
    let stage='Arbejdskonto';
    const progress=name=>{stage=name;if(ctrl===pending)info.textContent=name+' …'};
    const ctrl=new AbortController();pending=ctrl;
    const timeout=setTimeout(()=>ctrl.abort(),45000);
    try{
      const data=await loadDay(ctrl.signal,date,accountLock,progress,inside);
      if(ctrl!==pending||!dialog.open||document.hidden||!(inside?inside():atWorkSite()))return;
      if(ctrl.signal.aborted)throw Error('timeout');
      if(keep?.day===data.day.date){filter=keep.filter;query=keep.query;importantOnly=keep.importantOnly}
      shown=data;accountLock={id:data.who.id,name:data.who.name};
      draw();
      const until=10*60*1000,now=data.who.stamp;
      let delay=until;
      if(handoverWorkDate(now+until)!==data.who.workday){
        delay=60000-now%60000;
        while(delay<until&&handoverWorkDate(now+delay)===data.who.workday)delay+=60000;
      }
      life=setTimeout(close,Math.max(1,delay-1000));
    }catch(error){
      if(ctrl!==pending||!dialog.open||document.hidden||(inside&&!inside()))return;
      shown=null;
      const messages={
        extension:'Tampermonkey kunne ikke starte opslaget. Kontrollér scriptets adgang til SharePoint.',
        address:'Safari kunne ikke bekræfte SharePoint-adressen. Kontrollér din arbejdskonto.',
        headers:'Svaret fra SharePoint var ufuldstændigt.',
        date:'Tidspunktet fra SharePoint mangler. Arbejdsdagen kan ikke fastslås.',
        format:'Overleveringen kunne ikke læses. Microsoft kan kræve login.',
        connection:'Ingen forbindelse til overleveringen. Kontrollér din adgang til SharePoint i Safari.',
        time:'Opslaget hos SharePoint tog for lang tid.',
        denied:'Microsoft 365 afviste adgang. Kontrollér din arbejdskonto og dine SharePoint-rettigheder.',
        busy:'SharePoint er optaget. Prøv senere.',
        switch:'Konto eller arbejdsdag skiftede. Luk og åbn overleveringen igen.',
        changed:'Overleveringen blev ændret under læsning og kunne ikke vises sikkert. Hent den igen.'
      };
      const box=screenView('Overlevering');
      box.append(alert(ctrl.signal.aborted?'Overlevering tog mere end 45 sekunder. Prøv senere.':
        messages[error.message]||'Kunne ikke hente en samlet visning. Kontrollér din arbejdskonto i Safari, og prøv igen.'),
        el('div','meta','Stoppet ved '+stage+' · 0.6.2'));
      if(!['switch','busy'].includes(error.message))box.append(button('Hent igen',()=>load(date),inside?'primary':'secondary'));
      if(inside){
        if(!['busy','switch'].includes(error.message))box.append(
          button('Åbn i SharePoint',e=>switchPage(workSite+'/',e),'secondary'),
          el('p','muted','Brug kun denne mulighed, hvis du vil forlade Temponizer og åbne jeres SharePoint-side.'));
      }else box.append(button('Ledige vagter',e=>switchPage(freeList,e),'link'));
      box.dataset.result='error';
    }finally{
      clearTimeout(timeout);
      if(ctrl===pending)pending=null;
    }
  }
  function mail(){
    const area=screenView('Mailtekst',draw),day=shown.day;
    const saved=day.delivery||day.savedMail;
    area.append(el('div','context',dk(day.date)+' · '+(day.state==='sent'?'Registreret sendt':day.state==='outlook'?'Outlook-kladde':'Gemt udkast')));
    if(!saved){area.append(alert('Der er ingen gemt mailtekst for denne dag.'));return}
    const panel=el('article','event');
    panel.append(el('strong','customer',saved.subject),el('div','meta',stamp(saved.savedAt||saved.requestedAt)),el('p','bodytext',saved.body));
    area.append(alert('Arkiveret tekst. Senere ændringer kan mangle. Levering er ikke bekræftet her.'),panel);
  }
  function draw(){
    const {day,who,stored}=shown;
    const area=screenView('Overlevering');
    const title=el('div','between');
    const date=el('input','calendarDate');
    date.type='date';date.max=who.workday;date.value=day.date;date.setAttribute('aria-label','Vælg arbejdsdag');
    const go=button('Vis dag',()=>{if(date.value && date.value<=who.workday && date.checkValidity())load(date.value)},'link');
    go.disabled=true;
    const validate=()=>{go.disabled=!(date.value && date.value<=who.workday && date.value!==day.date && date.checkValidity())};
    date.addEventListener('change',validate);date.addEventListener('input',validate);
    title.append(date,go,button('I dag',()=>load(),'link'));title.hidden=true;
    const controls=el('div','dayNav');
    const prev=button('‹',()=>load(plus(day.date,-1)),'plainDay');
    const next=button('›',()=>load(plus(day.date,1)),'plainDay');
    next.disabled=day.date>=who.workday;
    prev.setAttribute('aria-label','Forrige dag');next.setAttribute('aria-label','Næste dag');
    const selected=button(dk(day.date)+(day.date===who.workday?' · I dag':' · Arkiv')+'  ▾',()=>{
       title.hidden=!title.hidden;selected.setAttribute('aria-expanded',String(!title.hidden));
    },'plainDay selectDay');
    selected.setAttribute('aria-label','Vælg dato');selected.setAttribute('aria-expanded','false');
    controls.append(prev,selected,next);
    const account=el('div','between info');
    account.append(el('span','',who.name+' · Hentet '+stamp(who.stamp)),
      button('Opdatér',()=>load(day.date===who.workday?undefined:day.date),'link'));
    const links=el('nav');
    links.append(button('Mailtekst',mail,'tab'),inside?
      button('Tilbage til Temponizer',close,'tab'):button('Ledige vagter',e=>switchPage(freeList,e),'tab'));
    area.append(account,controls,title);
    dialog.append(links);
    if(!stored)area.append(el('div','notice','Ingen gemt dagsrække. Eventuelle videreførte hændelser vises nedenfor.'));
    if(day.state!=='open')area.append(alert(day.closed?'Dagen er afsluttet. Du ser den gemte version.':'Der er åbnet en Outlook-kladde. Du ser den gemte version.'));
    const bar=el(inside?'select':'input','lookup');
    if(inside){
      bar.setAttribute('aria-label','Filtrér efter forfatter');
      const all=el('option','','Alle forfattere');all.value='';bar.append(all);
      const authors=new Map(day.notes.map(n=>[String(n.authorId),n.author]));
      for(const [id,name] of [...authors].sort((a,b)=>a[1].localeCompare(b[1],'da'))){
        const option=el('option','',name);option.value=id;bar.append(option);
      }
      if(!authors.has(query))query='';
    }else{
      bar.type='search';bar.placeholder='Søg i hændelser og opfølgninger';bar.setAttribute('aria-label',bar.placeholder);
      bar.autocomplete='off';bar.spellcheck=false;
    }
    bar.value=query;
    const controls2=el('div','dayFilters'),results=el('div','people');
    const only=button('Kun vigtige',()=>{importantOnly=!importantOnly;render()},'priorityChoice');
    only.setAttribute('aria-label','Kun vigtige');
    const items=new Map(),threads=[];
    for(const n of day.notes){
      if(!n.replyTo){
        const thread={root:n,replies:[]};threads.push(thread);items.set(n.id,thread);
      }else{
        const thread=items.get(n.replyTo);thread.replies.push(n);items.set(n.id,thread);
      }
    }
    const currentDay=day.date===who.workday&&!day.closed;
    const due=n=>currentDay&&!n.reviewReceipts&&!n.task?.finishedAt&&Date.parse(n.task?.remindAt)<=who.stamp;
    const groups={
      'Åbne':()=>true,
      'Vigtige':n=>n.important,
      'Mine':n=>n.task?.ownerId===who.id,
      'Påmindelser':n=>Boolean(n.task?.remindAt),
      'Uden ansvarlig':n=>!n.task?.ownerId,
      'Videreførte':n=>n.carryFrom&&n.carryFrom<day.date,
      'Afsluttede':()=>true
    };
    if(currentDay)groups['Forfaldne']=due;
    if(threads.some(t=>t.root.reviewReceipts))groups['Tjek Set']=()=>true;
    if(!Object.hasOwn(groups,filter)){filter='Åbne';importantOnly=false}
    function member(n,key){
      if(n.reviewReceipts)return key==='Tjek Set';
      return key!=='Tjek Set'&&Boolean(n.task?.finishedAt)===(key==='Afsluttede')&&groups[key](n);
    }
    function render(){
      const term=query.trim().toLocaleLowerCase('da');
      const pool=threads.filter(({root:n,replies})=>!term||[n,...replies].some(x=>inside?String(x.authorId)===term:
          (x.text+' '+x.author+' '+(x.task?.ownerName||'')).toLocaleLowerCase('da').includes(term)));
      const matches=pool.filter(({root:n})=>member(n,filter)&&(!importantOnly||n.important));
      for(const btn of controls2.querySelectorAll('button')){
        const key=btn.getAttribute('aria-label');
        const total=pool.filter(t=>member(t.root,key)).length;
        btn.lastChild.textContent=String(total);
        btn.setAttribute('aria-description',total+' i udvalget');
        btn.setAttribute('aria-pressed',String(key===filter));
        btn.classList.toggle('overdue',key==='Forfaldne'&&total>0);
      }
      only.setAttribute('aria-pressed',String(importantOnly));
      only.hidden=['Vigtige','Afsluttede','Tjek Set','Åbne'].includes(filter);
      results.replaceChildren();
      results.append(el('div','caption',matches.length+' vist'+(matches.length===1?' hændelse':'e hændelser')+' · '+filter+(importantOnly?' · Kun vigtige':'')));
      if(filter==='Tjek Set')results.append(alert('Mulige afslutninger. Kontrollér kvitteringer på pc.'));
      const rank=n=>due(n)?0:n.important?1:2;
      matches.reverse().sort((a,b)=>rank(a.root)-rank(b.root));
      for(const {root:n,replies} of matches){
        const event=el('article','event'),tags=el('div','chips'),task=n.task||{};
        if(n.reviewReceipts)tags.append(el('span','badge','Tjek kvitteringer på pc'));
        if(n.important)tags.append(el('span','markImportant','Vigtigt'));
        if(n.carryFrom && n.carryFrom<day.date)tags.append(el('span','badge','Fra '+dk(n.carryFrom)));
        if(task.finishedAt)tags.append(el('span','badge','Afsluttet'));
        event.append(tags,el('strong','customer',n.author),el('span','meta',stamp(n.createdAt)+(n.editedAt?' · Rettet '+stamp(n.editedAt):'')),textOf(n));
        if(task.remindAt)event.append(el('div','reminder',(due(n)?'Forfalden · ':'Påmindelse · ')+stamp(task.remindAt)));
        if(task.ownerName)event.append(el('div','positive','Ansvarlig · '+task.ownerName));
        if(task.finishedAt)event.append(el('div','meta','Afsluttet af '+task.finishedBy+' · '+stamp(task.finishedAt)));
        if(n.carryForward)event.append(el('div','meta','Set · '+(n.carrySeen?.length?n.carrySeen.join(', '):'Ingen gemt kvittering')));
        for(const reply of replies){
          const line=el('div','reply');
          line.append(el('strong','',reply.author),el('div','meta',stamp(reply.createdAt)+(reply.editedAt?' · Rettet '+stamp(reply.editedAt):'')),textOf(reply));event.append(line);
        }
        results.append(event);
      }
      if(!matches.length)results.append(el('div','notice','Ingen viste hændelser matcher dit valg.'));
    }
    for(const value of ['Åbne','Vigtige','Mine','Forfaldne','Påmindelser','Uden ansvarlig','Videreførte','Afsluttede','Tjek Set']){
      if(!Object.hasOwn(groups,value))continue;
      const chip=button('',()=>{filter=value;importantOnly=false;render()},'plainDay');
      chip.setAttribute('aria-label',value);
      chip.append(el('span','',value),el('b','dayCount'));
      controls2.append(chip);
    }
    bar.addEventListener(inside?'change':'input',()=>{query=bar.value;render()});
    const note=el('details','fold');
    note.append(el('summary','','Om denne visning'),el('p','notice','Arbejdsdagen skifter kl. 01 dansk tid. Mine viser åbne opgaver med din arbejdskonto som ansvarlig. Antal følger dit valg i søgefeltet eller forfatterlisten. Forfald gælder ved hentning. Kun gemte Set-kvitteringer vises. Forfatterens automatiske kvittering kan mangle, så en hændelse kan stå længere her end på pc. Tjek Set viser mulige afslutninger. Kun pc’en kontrollerer læserkredsen. Læsning kvitterer ikke. Visningen lukker efter 10 minutter.'));
    if(inside)note.append(el('p','notice','Her kan du vælge en forfatter for at se hændelser og svar. Fritekstsøgning findes på SharePoint.'));
    area.append(bar,controls2,only,results,note);
    render();area.dataset.result='ok';
  }
  return {load,end};
}
// Only a visible, unambiguous single-shift square can start a detail read.
function interestBox(row,id){
  const key='vagtlist_synlig_interesse_display_';
  const outer=row.querySelectorAll('.vagt_interesse > [id="'+key+id+'_single"]');
  if(outer.length!==1||!visible(outer[0])||outer[0].closest('tr')!==row||
     outer[0].closest('[aria-disabled="true" i],[disabled],[inert]')||getComputedStyle(outer[0]).pointerEvents==='none')return null;
  return outer[0].querySelector(':scope > [id="'+key+'number_'+id+'_single"]')?outer[0]:null;
}
function interestCards(root,item,live){
  const one=(parent,selector)=>{
    const hits=parent.querySelectorAll(selector);
    if(hits.length!==1)throw Error('shape');
    const node=hits[0];
    if(live&&!visible(node))throw Error('hidden');
    for(let n=node;n&&n!==root;n=n.parentElement){
      if(n.hidden||n.getAttribute('aria-hidden')==='true'||n.style.display==='none'||
         ['hidden','collapse'].includes(n.style.visibility)||n.style.opacity==='0')throw Error('hidden');
    }
    return node;
  };
  const field=(parent,key)=>{
    const node=one(parent,'.vikar_interresse_'+key+'_container');
    if(node.closest('[id^="sms" i],.vikar_interresse_list_book,.vikar_interresse_list_mobil_container')||
       [...node.querySelectorAll('*')].some(el=>!['B','STRONG','SPAN','BR'].includes(el.tagName)||el.attributes.length))throw Error('field');
    const value=(live?label(node):node.textContent).trim().replace(/\s+/g,' ');
    if(!value||value.length>160||value.includes('\uFFFD'))throw Error('value');
    return value;
  };
  const box=one(root,'.vikar_interresse_outer_container');
  if(field(box,'header')!=='Vikarer der allerede har markeret interesse')throw Error('heading');
  const rows=[...root.querySelectorAll('.vikar_interresse_list_container,[id^="vagter_synlig_container_"]')];
  if(rows.length!==item.count)throw Error('count');
  const seen=new Set();
  return rows.map(row=>{
    const ids=/^vagter_synlig_container_([1-9]\d*)_([1-9]\d*)$/.exec(row.id);
    if(!ids||ids[2]!==item.interestId||seen.has(ids[1])||!box.contains(row)||
       !row.classList.contains('vikar_interresse_list_container'))throw Error('identity');
    const id=ids[1];seen.add(id);
    for(const n of row.querySelectorAll('[id^="smsicon_"],[id^="smsdiv_"]')){
      if(!['smsicon_'+id,'smsdiv_'+id].includes(n.id))throw Error('identity');
    }
    for(const img of row.querySelectorAll('img[src*="vikarimages/"]')){
      if(!img.getAttribute('src').split('vikarimages/')[1]?.startsWith(id+'/'))throw Error('identity');
    }
    const inner=one(row,'.vikar_interresse_list_inner_container');
    const name=field(inner,'list_navn'),role=field(inner,'list_udd'),date=field(inner,'list_dato');
    const match=/^(\d{1,2})\/(\d{1,2}) kl\. ([01]?\d|2[0-3]):[0-5]\d$/.exec(date);
    if(!match||+match[1]<1||+match[2]<1||+match[2]>12||
       +match[1]>new Date(2000,+match[2],0).getDate())throw Error('date');
    return {id,name,role,date};
  });
}
async function requestInterest(item,signal){
  const id=item.interestId;
  if(!officePage()||finding||signal.aborted||!/^([1-9]\d*)$/.test(id)||
     item.key.toLowerCase()!=='vagtrow_single'+id||!unchanged(item))throw Error('context');
  const target=officeOrigin+'/index.php?page=update_vikar_synlighed_from_list&ajax=true&vagt_type=single&vagt_avail_id='+id+'&_='+Date.now();
  const response=await fetch(target,{method:'GET',mode:'same-origin',credentials:'same-origin',redirect:'error',
    cache:'no-store',signal,headers:{Accept:'text/html'}});
  if(response.status!==200||response.url!==target||response.redirected||response.headers.has('Content-Range')||
     !/^text\/html(?:;|$)/i.test(response.headers.get('Content-Type')||''))throw Error('response');
  const html=await response.text();
  if(signal.aborted||html.length>2000000)throw Error('body');
  // Parse in an inert template. Never attach the returned markup or its resources.
  const template=document.createElement('template');
  template.innerHTML=html;
  const root=template.content;
  if(root.querySelector('#login-form,form[action*="login" i],'+loginField))throw Error('login');
  return interestCards(root,item,false);
}
function watchInterests(item,header,active,show,failed){
  const control=new AbortController(),signal=control.signal;
  let timer,guard,observer;
  function stop(){
    clearTimeout(timer);clearInterval(guard);observer?.disconnect();
    control.abort();
  }
  function reject(changed=true){
    if(signal.aborted)return;
    stop();
    if(active())failed(changed);
  }
  const shape='.showsynlige_vikarer,.vikar_interresse_outer_container,.vikar_interresse_list_container,[id^="vagter_synlig_container_"]';
  const open=()=>[...document.querySelectorAll(shape)].filter(n=>!n.parentElement.closest(shape));
  async function load(){
    if(!active()||!officePage()||finding||!item.interestId||item.count<1||!unchanged(item))return reject();
    const square=interestBox(item.row,item.interestId),table=item.row.closest('table');
    const dialogs=open(),live=dialogs[0];
    if(!square||!header?.isConnected||!table?.contains(header)||dialogs.length>1||
       (live&&(!visible(live)||!live.matches('#popup_master_util_loading_content .showsynlige_vikarer'))))return reject();
    const current=()=>active()&&officePage()&&visible(header)&&visible(item.row)&&visible(square)&&
      table.contains(header)&&table.contains(item.row)&&(!live||visible(live))&&
      interest(item.row,item.interestId,'single')===item.count&&jobLink(item.row,'single',item.interestId)===item.link;
    const valid=()=>current()&&unchanged(item)&&interestBox(item.row,item.interestId)===square&&
      (live?open().length===1&&open()[0]===live:!open().length);
    observer=new MutationObserver(changes=>{
      if(signal.aborted)return;
      if(changes.some(c=>live?.contains(c.target))||!valid())reject();
    });
    const options={attributes:true,childList:true,subtree:true,characterData:true};
    observer.observe(item.row,options);observer.observe(header,options);
    observer.observe(item.row.parentElement,{childList:true});
    if(live)observer.observe(live,options);
    let previous;
    guard=setInterval(()=>{
      try{
        if(!current()||open().length!==dialogs.length||
          (live&&JSON.stringify(interestCards(live,item,true))!==previous))reject();
      }catch{reject()}
    },500);
    timer=setTimeout(()=>reject(false),12000);
    const entries=live?interestCards(live,item,true):await requestInterest(item,signal);
    clearTimeout(timer);
    if(signal.aborted)return;
    if(!valid())return reject();
    if(live)previous=JSON.stringify(entries);
    show(entries,Boolean(live));
  }
  load().catch(()=>reject(false));
  return stop;
}
// Consume only the mobile fragment. A SharePoint read also requires the tab's one-time invitation.
const workOrigin=new URL(workSite).origin,officeOrigin=new URL(freeList).origin;
function arrival(){
  const url=new URL(location.href);
  const marker=/^#ac-mobil-(overlevering|vagter|vikarer)-([0-9a-f]{32}|\d{13})(?:-([1-9]\d*))?$/.exec(url.hash);
  if(!marker||window.self!==window.top)return '';
  let from;
  try {
    url.hash='';
    history.replaceState(history.state,'',url.href);
    from=document.referrer?new URL(document.referrer):null;
  }catch{return ''}
  const elapsed=Date.now()-Number(marker[2]);
  const type=performance.getEntriesByType?.('navigation')?.[0]?.type;
  if(location.href!==url.href||document.hidden||
     (type&&type!=='navigate')||(!type&&performance.navigation?.type!==0))return '';
  const temp=from?.origin===officeOrigin;
  if(marker[1]==='overlevering'&&marker[2].length===32&&!marker[3]&&atWorkSite()&&
     (url.pathname===new URL(workSite).pathname||url.pathname===new URL(workSite).pathname+'/'||
      /^\/sites\/Vikarkonsulenter\/SitePages\/[^/]+\.aspx$/i.test(url.pathname)))return marker[2];
  if(!from||marker[2].length!==13||elapsed<0||elapsed>120000)return '';
  if(marker[1]==='vagter'&&!marker[3]&&url.href===freeList&&(temp||from.origin===workOrigin))return 'vagter';
  if(marker[1]==='vikarer'&&temp&&url.searchParams.get('vagt_avail_id')===marker[3]&&url.origin===officeOrigin&&['/','/index.php'].includes(url.pathname)&&
     /^\?page=findvikar&vagt_avail_id=[1-9]\d*(?:&redirect_cancel_url=freevagter)?$/.test(url.search))return 'vikarer';
  return '';
}
const destination=arrival();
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
  const match=boxes[0].id.match(/^vagtlist_synlig_interesse_display_number_([1-9]\d*)_(single|multi)$/i);
  if (!match || match[1]!==id || match[2].toLowerCase()!==kind) return null;
  const outer=boxes[0].parentElement.closest('[id^="vagtlist_synlig_interesse_display_"]');
  if(outer && outer.id!=='vagtlist_synlig_interesse_display_'+id+'_'+kind)return null;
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
    const returns=q.has('redirect_cancel_url');
    if(returns&&q.get('redirect_cancel_url')!=='freevagter')return '';
    if(url.origin!==location.origin || url.username || url.password || url.hash ||
       !['/','/index.php'].includes(url.pathname) || [...q].length!==(returns?3:2) ||
       q.get('page')!=='findvikar' || q.get('vagt_avail_id')!==id ||
       !/^[1-9]\d*$/.test(id))return '';
    paths.add(url.pathname+'?page=findvikar&vagt_avail_id='+id+(returns?'&redirect_cancel_url=freevagter':''));
  }
  return paths.size===1?[...paths][0]:'';
}
function jobLabel(value){
  return value.trim().replace(/\s+/g,' ').replace(/\s+:/g,':')
    .replace(/^bestillings\s*nr\.?:$/i,'Bestillings nr:')
    .replace(/^kunde\s*navn:$/i,'Kunde navn:');
}
function tabText(node){
  const text=label(node).replace(/\s*[-–—]\s*/g,' - ').replace(/\s*\(\s*(\d+)\s*\)$/,' ($1)');
  return /^(Matcher|Opdateret|Ikke opdateret|Frasorteret indst\.|Resten|Kandidater)( - Andre udd\.)?( \(\d+\))?$/i.test(text)?text:'';
}
function visibleJob(state={}){
  const stop=(message,wait=false)=>{state.issue=message;state.wait=wait;return null};
  const cells=[...document.querySelectorAll('td,th')].filter(c=>c.childElementCount<4&&
    jobLabel(c.textContent)==='Bestillings nr:'&&jobLabel(label(c))==='Bestillings nr:');
  if(!cells.length)return stop('Bestillingsnummeret er endnu ikke synligt.',true);
  if(cells.length!==1)return stop('Der er flere bestillingsnumre på siden. Åbn én vagt ad gangen.');
  const table=cells[0].closest('table');
  if(!table)return stop('Vagtinfo kunne ikke genkendes.');
  const map=new Map();
  const allowed=['Bestillings nr:','Kunde navn:','Dato:','Tidspunkt:','Uddannelse:','Kompetencer:','Indlagt pause:','Antal timer:','Kurser & attester:','Adresse:','Postnr/By:','Info til booker:','Kommentar fra kunden:','Intern kommentar:','Vagthændelser:'];
  const detail=/^Info til vikar( i besked)?:\s*\((Før|Efter) booking\)$/i;
  for(const row of table.rows)for(const cell of row.cells){
    const key=jobLabel(cell.innerText);
    if((!allowed.includes(key)&&!detail.test(key))||jobLabel(label(cell))!==key)continue;
    if(map.has(key)){
      if(allowed.slice(0,5).includes(key))return stop('Et felt i vagtinfo optræder flere gange.');
      map.set(key,'');continue;
    }
    const value=label(cell.nextElementSibling);
    map.set(key,allowed.includes(jobLabel(value))?'':value);
  }
  const [order,customer,date,time,role]=allowed.map(k=>map.get(k));
  if(!order)return stop('Bestillingsnummeret er ikke læsbart endnu.',true);
  if(order!==new URL(location.href).searchParams.get('vagt_avail_id'))return stop('Bestillingsnummeret stemmer ikke med den valgte vagt. Gå tilbage til Ledige vagter.');
  const missing=['kundenavn','dato','tidspunkt','uddannelse'].filter((_,i)=>![customer,date,time,role][i]);
  if(missing.length)return stop('Vagtinfo mangler '+missing.join(', ')+'.',true);
  const all=categories();
  const active=all.filter(tab=>tab.classList.contains('ver5tab_on'));
  if(!active.length)return stop('Ingen aktiv vikarkategori er synlig endnu.',true);
  if(active.length!==1)return stop('Flere vikarkategorier er valgt på samme tid.');
  const category=tabText(active[0]);
  if(!category)return stop('Navnet på den valgte vikarkategori kunne ikke aflæses.',true);
  const tabs=all.map(tabText).filter(Boolean);
  if(tabs.filter(t=>t===category).length!==1)return stop('Den valgte vikarkategori optræder flere gange.');
  const extra=allowed.slice(5).filter(k=>map.has(k)||k==='Info til booker:').map(k=>[k.slice(0,-1),map.get(k)||'Ikke aflæst']);
  for(const [key,value] of map)if(detail.test(key)&&value)extra.push([key.replace(':',''),value]);
  return {order,customer,date,time,role,category,tabs,extra};
}
function categories(){
  return [...document.querySelectorAll('.worker-tab')].filter(visible);
}
function showCategories(job,selected){
  if(!rightPage() || !finding || !job || JSON.stringify(visibleJob())!==JSON.stringify(job))return false;
  const tabs=categories();
  if(!tabs.length)return false;
  if(!selected){
    tabs[0].scrollIntoView({block:'center',inline:'start',behavior:'instant'});
    return true;
  }
  const exact=tabs.filter(t=>tabText(t)===selected);
  if(!job.tabs.includes(selected)||exact.length!==1)return false;
  const tab=exact[0];
  if(tab.closest('[aria-disabled="true" i],[disabled],[inert]')||getComputedStyle(tab).pointerEvents==='none')return false;
  highlight(tab);
  return true;
}
// Track headings by their column spans. Never infer a worker's identity from position.
function workerColumns(row){
  const cells=[...row.cells];
  if(!cells.length||!row.querySelector('th')||!visible(row)||cells.some(c=>c.rowSpan!==1))return null;
  const labels=cells.map(c=>label(c).toLocaleLowerCase('da'));
  const name=labels.indexOf('navn');
  if(name<1||cells[name].tagName!=='TH'||cells[name].colSpan!==2||labels.lastIndexOf('navn')!==name)return null;
  for(const [delta,key] of [[1,'vigtig'],[3,'kalender'],[4,'titel'],[7,'ønsker']]){
    if(labels[name+delta]!==key||labels.indexOf(key)!==labels.lastIndexOf(key))return null;
  }
  if(!cells[name+8]||cells.slice(name+1,name+9).some(c=>c.colSpan!==1)||
     (visible(cells[name+8])&&labels[name+8]!=='km'))return null;
  const span=slice=>slice.reduce((total,c)=>total+c.colSpan,0);
  return {row,width:span(cells),name:span(cells.slice(0,name))+1,km:labels[name+8]==='km'};
}
function workerList() {
  const state={items:[],partial:true};
  const job=visibleJob(state);
  if(!job)return state;
  const reject=(issue,wait=false)=>({...state,job,issue,wait});
  const headers=[...new Set([...document.querySelectorAll('th')].map(th=>th.closest('tr')).filter(Boolean))].map(workerColumns).filter(Boolean);
  const rows=[...document.querySelectorAll('tr[id^="row_"]')].filter(visible);
  if(!headers.length){
    if(!rows.length&&job.category.endsWith('(0)'))return {job,items:[],partial:false,evidence:categories().find(t=>tabText(t)===job.category)};
    return reject('Vikarlistens kolonner kunne ikke genkendes.',true);
  }
  if(headers.length!==1)return reject('Der er flere synlige vikarlister. Vælg én kategori i Temponizer.');
  const layout=headers[0],table=layout.row.closest('table');
  if(!table||rows.some(r=>r.closest('table')!==table))return reject('Vikarrækkerne hører til forskellige tabeller.');
  if([...table.rows].some(r=>[...r.cells].some(c=>c.rowSpan!==1)))return reject('Vikarlistens kolonner går på tværs af rækker.');
  const ids=new Map();
  for(const row of rows) ids.set(row.id,(ids.get(row.id)||0)+1);
  const items=[];
  for(const row of rows) {
    const key=row.id;
    const id=key.match(/^row_([1-9]\d*)$/)?.[1];
    if(!id || ids.get(key)!==1) continue;
    if(row.cells.length!==layout.width || [...row.cells].some(c=>c.colSpan!==1 || c.rowSpan!==1) ||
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
      if(link.closest('td')===row.cells[layout.name] && name && !/^(\d+|Kalender|Stamdata|Kommunikation|Log|Profil)$/i.test(name)) names.add(name);
      return true;
    });
    if(!valid || names.size!==1) continue;
    const [name]=names;
    const [note,calendar,title,dist]=[1,3,4,8].map(i=>label(row.cells[layout.name+i]));
    const km=layout.km && /^\d+([,.]\d+)?\s*km$/i.test(dist)?dist:'Afstand ukendt';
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
  if(expected!==undefined && rows.length>Number(expected))return reject('Der er flere vikarrækker end angivet i kategorien.');
  if(!unique.length&&expected!=='0'){
    if(!rows.length)return reject('Der er endnu ingen synlige vikarrækker i kategorien.',true);
    return reject('Vikarernes navne og profillinks kunne ikke bekræftes.',true);
  }
  const partial=rows.length!==unique.length || (expected!==undefined && Number(expected)!==unique.length);
  return {job,evidence:layout.row,items:unique,partial,follow:partial};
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
    const interestId=kind==='single' && count>0 && link && interestBox(row,m[2])?m[2]:'';
    const data={date,time,role,customer,order,count,kind,link,interestId};
    items.push({...data,key:row.id,row,signature:JSON.stringify(data)});
  }
  return {items,partial,evidence:header};
}
let clearHighlight=()=>{};
function unchanged(item){
  const current=read().items.filter(v=>v.key===item.key);
  return current.length===1 && current[0].row===item.row && current[0].signature===item.signature;
}
function openWorkers(item,event){
  if(!event?.isTrusted || finding || !item.link || !unchanged(item))return false;
  const page=new URL(item.link,location.origin);
  const selected=page.searchParams.get('vagt_avail_id');
  if(!selected||page.origin!==location.origin)return false;
  location.assign(page.href+'#ac-mobil-vikarer-'+Date.now()+'-'+selected);
  return true;
}
function mark(item) {
  clearHighlight();
  if(!unchanged(item))return false;
  highlight(item.row);
  return true;
}
function highlight(row){
  clearHighlight();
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
}
let switching=false;
async function switchPage(url,event){
  if(!event?.isTrusted||document.hidden||location.href!==initialUrl)return;
  if(url===workSite+'/'&&location.origin===officeOrigin){
    if(switching)return;
    const trigger=event.currentTarget;
    switching=true;
    const tag=await invite();
    switching=false;
    if(document.hidden||location.href!==initialUrl||!trigger?.isConnected||!trigger.closest('dialog')?.open)return;
    location.assign(url+tag);
  }else if(url===freeList&&(location.origin===officeOrigin||atWorkSite())){
    location.assign(url+'#ac-mobil-vagter-'+Date.now());
  }
}
if (typeof HTMLDialogElement!=='undefined' && HTMLDialogElement.prototype.showModal && window.self===window.top){
  if(rightPage())mount({read,finding,mark,openWorkers,showCategories,arrived:destination===(finding?'vikarer':'vagter')});
  else if(atWorkSite()){
    const show=approved=>{
      if(!atWorkSite()||location.href!==initialUrl)return;
      mount({handover:true,arrived:approved&&!document.hidden});
    };
    if(/^[a-f0-9]{32}$/.test(destination))redeem(destination).then(show);
    else show(false);
  }
  else if(officePage()){
    mount({home:true,read:()=>({items:[],partial:false,evidence:document.querySelector('#aktivitet_idag, #themaincontent .dashboard_content_inner')})});
  }
}
})();
