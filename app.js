// OrderDesk, step 1: reads the open Outlook email; orders and tags are saved on this computer only.
const EMPTY={customers:[],orders:[],tags:[],notes:[],mails:{},next:1};
let db=structuredClone(EMPTY),cur=null,store='',seq=0;
let ui={sel:null,order:null,browse:false,page:'map',cust:null,edit:false,q:'',c:'',o:'',err:'',mode:null,nn:'',tx:'',picked:new Set()},undo,timer,drag=null;
const $=s=>document.querySelector(s);
const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const mail=i=>db.mails[i]||(cur&&cur.id==i?cur:undefined),cust=i=>db.customers.find(x=>x.id==i),ord=i=>db.orders.find(x=>x.id==i);
const norm=s=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().trim();
const day=t=>{const d=new Date(t);return d.toLocaleDateString('en-US',{day:'numeric',month:'short',...(d.getFullYear()==new Date().getFullYear()?{}:{year:'numeric'})})};
const time=t=>new Date(t).toLocaleTimeString('en-US',{hour:'numeric',minute:'2-digit'});
const ordersOf=m=>db.tags.filter(t=>t.m==m).map(t=>ord(t.o));
const mailsOf=o=>db.tags.filter(t=>t.o==o).map(t=>mail(t.m)).sort((a,b)=>a.t.localeCompare(b.t));
const plural=n=>n+(n==1?' email':' emails');
const title=o=>cust(o.c).name+' · '+o.num;
// public mail domains are shared by strangers, so there only the exact address counts as ours
const PUBLIC=/^(gmail|outlook|hotmail|live|msn|yahoo|icloud|aol)\./;
function isUs(addr){const me=Office.context.mailbox.userProfile.emailAddress.toLowerCase(),a=(addr||'').toLowerCase(),d=me.split('@')[1];return a==me||(!PUBLIC.test(d)&&a.endsWith('@'+d))}
function load(){try{db={...structuredClone(EMPTY),...JSON.parse(localStorage.getItem(store)||'{}')}}catch{db=structuredClone(EMPTY)}}
function save(){const used=new Set(db.tags.map(t=>t.m));for(const k in db.mails)if(!used.has(k))delete db.mails[k];
  try{localStorage.setItem(store,JSON.stringify(db));return true}catch{return false}}
function say(html){$('#toast').innerHTML=html;$('#toast').hidden=false;clearTimeout(timer);timer=setTimeout(()=>$('#toast').hidden=true,7000)}
function change(text,fn){undo=JSON.stringify(db);fn();fix();const ok=save();render();
  say(ok?`<span>${esc(text)}</span><button data-a="undo">Undo</button>`:'<span>This change could not be saved on this computer.</span>')}
// keep the shown order valid for the open email
function fix(){if(ui.cust&&!cust(ui.cust))ui.cust=null;if(ui.browse&&ord(ui.order))return;ui.browse=false;const os=ordersOf(ui.sel);if(!os.some(o=>o.id==ui.order))ui.order=os[0]?.id??null}
function link(m,o){if(cur&&cur.id==m){const{b,...info}=cur;db.mails[m]=info}if(!db.tags.some(t=>t.m==m&&t.o==o))db.tags.push({m,o})}
const hasNum=(o,n)=>o.num.split(/\D+/).includes(n);
function detected(m){return[...new Set([...(m.s+'\n'+m.b).matchAll(/(?:#|\b(?:order|claim|po)\s*#?\s*)(\d{3,8})\b/gi)].map(x=>x[1]))].filter(n=>!ordersOf(m.id).some(o=>hasNum(o,n)))}
function known(m){if(isUs(m.addr))return'';const t=db.tags.find(t=>mail(t.m).addr==m.addr);return t?cust(ord(t.o).c).name:''}
const notesOf=(m,o)=>db.notes.filter(n=>n.m==m&&(!o||n.o==o));
function box(o,ms){
  if(ui.mode=='ask')return`<div class="box">Do you want to edit “${esc(o.num)}”?<div class="pick"><button class="main" data-a="num">Yes, edit</button><button data-a="cancel">No</button></div></div>`;
  if(ui.mode=='num')return`<form id="fnum" class="box"><label for="nn" style="margin-top:0">New name</label>${field('nn','maxlength="40"')}<div class="mute">This changes it for every email in this order.</div><div class="err" role="alert">${esc(ui.err)}</div><div class="pick"><button class="main">Save</button><button type="button" data-a="cancel">Cancel</button></div></form>`;
  if(ui.mode=='merge'){const x=ord(ui.merge);return`<div class="box"><strong>${esc(x.num)}</strong> already exists for ${esc(cust(x.c).name)}. Move ${ms.length==1?'this email':'these '+plural(ms.length)} there?<div class="pick"><button class="main" data-a="merge">Yes, move</button><button data-a="cancel">No</button></div></div>`}
  if(ui.mode=='tag')return`<form id="ftag" class="box"><label for="tx" style="margin-top:0">Tag</label>${field('tx','maxlength="40" placeholder="For example: Urgent"')}<div class="mute" style="margin-top:8px">Check the emails below that should have it. <button type="button" class="link" data-a="all">Select all</button></div><div class="err" role="alert">${esc(ui.err)}</div><div class="pick"><button class="main">Add tag</button><button type="button" data-a="cancel">Cancel</button></div></form>`;
  return'';
}
const field=(id,attrs)=>`<input id="${id}" ${attrs} autocomplete="off" role="combobox" aria-autocomplete="list" aria-expanded="false" aria-controls="${id}-s" value="${esc(ui[id])}"><div id="${id}-s" class="sugs" role="listbox"></div>`;
// edit distance that counts two swapped characters as one mistake
function dist(a,b){const d=[...Array(a.length+1)].map((_,i)=>[i]);for(let j=0;j<=b.length;j++)d[0][j]=j;
  for(let i=1;i<=a.length;i++)for(let j=1;j<=b.length;j++){const k=a[i-1]==b[j-1]?0:1;d[i][j]=Math.min(d[i-1][j]+1,d[i][j-1]+1,d[i-1][j-1]+k);
    if(i>1&&j>1&&a[i-1]==b[j-2]&&a[i-2]==b[j-1])d[i][j]=Math.min(d[i][j],d[i-2][j-2]+1)}return d[a.length][b.length]}
// lower is a better match, Infinity is no match
function wordScore(q,w){
  if(w==q)return 0;if(w.startsWith(q))return.5;if(q.length>1&&w.includes(q))return 1;
  if(/^\d+$/.test(q))return q.length>3&&q.length==w.length&&[...q].sort().join()==[...w].sort().join()&&dist(q,w)==1?3:Infinity;
  const allow=q.length<4?0:q.length<6?1:2;let best=Infinity;
  if(allow)for(const n of[-1,0,1])best=Math.min(best,dist(q,w.slice(0,q.length+n)));
  return best<=allow?2+best:Infinity}
// every typed word must match some word, in any order
function score(query,text){const q=norm(query.replace(/#/g,' ')).split(/\s+/).filter(Boolean),w=norm(text).split(/\s+/);if(!q.length)return Infinity;
  const all=[...w,w.join('')];return q.reduce((sum,x)=>sum+Math.min(...all.map(y=>wordScore(x,y))),0)+w.length*.01}
function matches(id){const q=ui[id];let list;
  if(id=='c')list=db.customers.map(c=>({v:c.name,s:score(q,c.name),note:''}));
  if(id=='o')list=db.orders.map(o=>{const n=cust(o.c).name;return{v:o.num,c:n,note:n,s:score(q,o.num+' '+n)-(norm(n)==norm(ui.c)?.2:0)}});
  if(id=='nn')list=db.orders.filter(o=>o.id!=ui.order).map(o=>({v:o.num,note:cust(o.c).name,s:score(q,o.num)}));
  if(id=='tx')list=[...new Set(db.notes.map(n=>n.x))].map(x=>({v:x,s:score(q,x),note:''}));
  return list.filter(x=>x.s<Infinity).sort((a,b)=>a.s-b.s||a.v.localeCompare(b.v)).slice(0,6)}
function closeSugs(){document.querySelectorAll('.sugs').forEach(x=>{x.innerHTML='';const i=x.previousElementSibling;i.setAttribute('aria-expanded','false');i.removeAttribute('aria-activedescendant')})}
function suggest(id){closeSugs();const q=ui[id].trim(),box=$('#'+id+'-s');if(!q||!box)return;const m=matches(id),exact=(id=='c'?db.customers.map(c=>c.name):db.orders.map(o=>o.num)).some(x=>norm(x)==norm(q.replace(/^#/,'')));
  box.innerHTML=m.map((x,i)=>`<button type="button" role="option" id="${id}-${i}" tabindex="-1" aria-selected="false" data-a="choose" data-f="${id}" data-v="${esc(x.v)}" data-c="${esc(x.c||'')}"><span>${esc(x.v)}</span><span class="mute">${esc(x.note)}</span></button>`).join('')+
   (exact||id=='tx'?'':id=='c'?`<p class="mute">New customer: “${esc(q)}”</p>`:`<p class="mute">New ${id=='nn'?'name':'order'}: “${esc(q.replace(/^#/,''))}”</p>`);
  $('#'+id).setAttribute('aria-expanded',String(m.length>0))}
function choose(b){const d=b.dataset;ui[d.f]=d.v;$('#'+d.f).value=d.v;if(d.f=='o'&&d.c){ui.c=d.c;$('#c').value=d.c}closeSugs();$('#'+d.f).focus()}
function form(){return`<form id="tag"><label for="c">Customer</label>${field('c','placeholder="Type to search"')}
 <label for="o">Order</label>${field('o','maxlength="40" placeholder="For example: 3137 or claim 3137"')}<div class="err" role="alert">${esc(ui.err)}</div><button class="main">Add to order</button></form>`}
function mapView(){
  const m=cur,os=m?ordersOf(m.id):[];
  if(!m&&!ui.browse)return'<h2 class="title">No email open</h2><div class="mute">Select an email in Outlook to see its order.</div>';
  const found=ui.browse?'':detected(m).map(n=>{const v=db.orders.filter(x=>hasNum(x,n));return v.length?`<div class="found">This email mentions <strong>${n}</strong>.<div class="pick">${v.map(o=>`<button data-a="accept" data-o="${o.id}">Add to ${esc(title(o))}</button>`).join('')}</div></div>`:''}).join('');
  if(!os.length&&!ui.browse)return`<h2 class="title">No order</h2><div class="mute">Choose the customer and order for this email.</div>${found}${form()}`;
  const o=ord(ui.order),ms=mailsOf(o.id);
  return(ui.browse?'<button class="link" data-a="map">← Back to the open email</button>':os.length>1?`<div class="pick">${os.map(x=>`<button data-a="pick" data-o="${x.id}" aria-pressed="${x.id==o.id}">${esc(x.num)}</button>`).join('')}</div>`:'')+
  `<div class="head"><h2 class="title"><button class="num" data-a="ask" title="Edit" aria-label="${esc(o.num)}, edit">${esc(o.num)}</button></h2><button class="plus" data-a="${ui.mode=='tag'?'cancel':'tag'}" title="${ui.mode=='tag'?'Close':'Add tag'}" aria-label="${ui.mode=='tag'?'Close tag menu':'Add tag'}" aria-expanded="${ui.mode=='tag'}">${ui.mode=='tag'?'−':'+'}</button></div><div>${esc(cust(o.c).name)} <span class="mute">· ${plural(ms.length)}</span></div>${box(o,ms)}
  <ol class="map">${ms.map(x=>`<li class="${isUs(x.addr)?'us':''} ${x.id==ui.sel?'here':''}">${ui.mode=='tag'?`<label class="stop"><input type="checkbox" data-pick="${esc(x.id)}" ${ui.picked.has(x.id)?'checked':''}><div>`:`<button class="stop" data-a="go" data-m="${esc(x.id)}" ${x.id==ui.sel?'aria-current="true"':''}>`}<div class="row"><strong class="cut">${esc(x.from)}</strong><span class="mute" style="white-space:nowrap">${day(x.t)}, ${time(x.t)}</span></div><div class="cut">${esc(x.s)}</div><div class="dir">${isUs(x.addr)?'Our reply':'Customer message'}${x.id==ui.sel?' · <strong>You are here</strong>':''}</div>${ui.mode=='tag'?'</div></label>':'</button>'}<div class="chips">${notesOf(x.id,o.id).map(n=>`<span class="chip">${esc(n.x)}<button data-a="unnote" data-m="${esc(x.id)}" data-x="${esc(n.x)}" aria-label="Remove tag ${esc(n.x)}">✕</button></span>`).join('')}</div></li>`).join('')}</ol>${found}
  ${ui.browse?'':`<div class="edit"><button class="link" data-a="edit" aria-expanded="${ui.edit}">${ui.edit?'Close':'Change order for this email'}</button>${ui.edit?os.map(x=>`<div class="row has"><span>${esc(title(x))}</span><button data-a="remove" data-o="${x.id}" aria-label="Remove ${esc(title(x))}">Remove</button></div>`).join('')+form():''}</div>`}`;
}
function hits(){const q=ui.q.trim(),by=(a,b)=>a.s-b.s||a.n.localeCompare(b.n);
  const cs=db.customers.map(c=>({c,n:c.name,s:q?score(q,c.name):0})).filter(x=>x.s<Infinity).sort(by);
  const os=q?db.orders.map(o=>({o,n:o.num,s:score(q,o.num+' '+cust(o.c).name)})).filter(x=>x.s<Infinity).sort(by):[];
  const count=c=>{const n=db.orders.filter(o=>o.c==c.id).length;return n+(n==1?' order':' orders')};
  return(os.length?'<h3>Orders</h3>'+os.map(({o})=>`<button class="item" data-a="order" data-o="${o.id}"><span><strong>${esc(o.num)}</strong><br><span class="mute">${esc(cust(o.c).name)}</span></span><span class="mute">${plural(mailsOf(o.id).length)}</span></button>`).join(''):'')+
   (cs.length?'<h3>Customers</h3>'+cs.map(({c})=>`<button class="item" data-a="cust" data-c="${c.id}"><strong>${esc(c.name)}</strong><span class="mute">${count(c)}</span></button>`).join(''):'')||`<p class="mute">${q?'Nothing found.':'No customers yet. Add an email to an order to create the first one.'}</p>`}
const icon=x=>`<svg width="18" height="18" viewBox="0 0 18 18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true">${x?'<path d="M4 4l10 10M14 4L4 14"/>':'<circle cx="7.5" cy="7.5" r="5"/><path d="M11.5 11.5L16 16"/>'}</svg>`;
const topbar=()=>{const on=ui.page=='cust';return`<div class="top"><strong>OrderDesk</strong><button class="lens" data-a="${on?'map':'search'}" title="${on?'Close search':'Search'}" aria-label="${on?'Close search':'Search'}">${icon(on)}</button></div>`};
function custView(){
  if(!ui.cust)return`<label for="q">Search orders and customers</label><input id="q" type="search" autocomplete="off" placeholder="For example: 3137, claim 3137 or ABC" value="${esc(ui.q)}"><div id="hits">${hits()}</div>`;
  return`<button class="link" data-a="custs">← Search</button><h2 class="title">${esc(cust(ui.cust).name)}</h2><div class="mute">Click an order to see its map. You can also drag an email to another order.</div>`+
  db.orders.filter(o=>o.c==ui.cust).map(o=>{const ms=mailsOf(o.id);return`<div class="folder" data-drop="${o.id}"><button class="item" data-a="order" data-o="${o.id}" ${ms.length?'':'disabled'}><strong>${esc(o.num)}</strong><span class="mute">${plural(ms.length)}</span></button>${ms.map(m=>`<div class="drag cut" draggable="true" data-m="${esc(m.id)}" data-o="${o.id}">${esc(m.s)}</div>`).join('')}</div>`}).join('');
}
function render(){$('#panel').innerHTML=topbar()+(ui.page=='map'?mapView():custView())+'<p class="mute foot">Saved on this computer only. Not shared with your team yet.</p>'}
function prefill(){if(!cur||ordersOf(cur.id).length)return;ui.c=ui.c||known(cur);ui.o=ui.o||detected(cur).find(n=>!db.orders.some(o=>hasNum(o,n)))||''}
function showItem(){
  const n=++seq,it=Office.context.mailbox.item;
  cur=it&&it.internetMessageId?{id:it.internetMessageId,item:it.itemId,from:it.from?.displayName||it.from?.emailAddress||'Unknown sender',addr:it.from?.emailAddress||'',t:it.dateTimeCreated.toISOString(),s:it.subject||'(No subject)',b:''}:null;
  Object.assign(ui,{sel:cur?.id??null,browse:false,page:'map',mode:null,edit:false,err:'',c:'',o:''});fix();prefill();render();
  if(cur)it.body.getAsync('text',r=>{
    if(n!=seq||r.status!='succeeded')return; // another email was opened meanwhile
    cur.b=r.value;if(ui.page!='map'||ui.mode||ui.edit||ui.browse||document.activeElement?.tagName=='INPUT')return;prefill();render()});
}
// Outlook does not let an add-in change the selected email, so others open in their own window
function openMail(id){if(id==ui.sel)return;try{Office.context.mailbox.displayMessageForm(mail(id).item)}catch{say('<span>Outlook could not open this email. It may have been moved or deleted.</span>')}}
document.addEventListener('click',e=>{const b=e.target.closest('[data-a]');if(!b)return;const d=b.dataset;
  switch(d.a){
   case'go':openMail(d.m);break;
   case'pick':ui.order=+d.o;ui.mode=null;render();break;
   case'edit':ui.mode=null;ui.edit=!ui.edit;ui.err=ui.o='';ui.c=ui.edit?cust(ord(ui.order).c).name:'';render();break;
   case'search':Object.assign(ui,{page:'cust',cust:null,q:'',mode:null,edit:false,err:''});render();$('#q').focus();break;
   case'merge':{const a=ui.order,b=ui.merge,n=mailsOf(a).length,mv=l=>{const seen=new Set();return l.map(t=>t.o==a?{...t,o:b}:t).filter(t=>{const k=JSON.stringify([t.m,t.o,t.x]);return!seen.has(k)&&seen.add(k)})};
     change(`${plural(n)} moved to ${title(ord(b))}`,()=>{db.tags=mv(db.tags);db.notes=mv(db.notes);db.orders=db.orders.filter(o=>o.id!=a);ui.order=b;ui.mode=null});break}
   case'choose':choose(b);break;
   case'ask':ui.mode=ui.mode=='ask'?null:'ask';ui.edit=false;ui.err='';render();break;
   case'num':ui.mode='num';ui.nn=ord(ui.order).num;render();$('#nn').select();break;
   case'tag':ui.mode='tag';ui.edit=false;ui.err=ui.tx='';ui.picked=new Set(ui.browse?[]:[ui.sel]);render();$('#tx').focus();break;
   case'all':mailsOf(ui.order).forEach(m=>ui.picked.add(m.id));render();break;
   case'cancel':{const f=ui.mode=='tag'?'.plus':'.num';ui.mode=null;ui.err='';render();$(f).focus();break}
   case'unnote':change(`Tag “${d.x}” removed`,()=>{db.notes=db.notes.filter(n=>!(n.m==d.m&&n.o==ui.order&&n.x==d.x))});break;
   case'custs':ui.mode=null;ui.edit=false;ui.page='cust';ui.cust=null;render();break;
   case'map':ui.page='map';ui.mode=null;ui.browse=false;fix();render();break;
   case'cust':ui.cust=+d.c;render();break;
   case'order':{const ms=mailsOf(d.o);if(!ms.length){ui.cust=ord(d.o).c;render();break}Object.assign(ui,{page:'map',mode:null,edit:false,err:'',order:+d.o,browse:!ms.some(m=>m.id==ui.sel)});render();break}
   case'accept':change('Added to '+title(ord(d.o)),()=>{link(ui.sel,+d.o);ui.order=+d.o});break;
   case'remove':change('Removed from '+title(ord(d.o)),()=>{db.tags=db.tags.filter(t=>!(t.m==ui.sel&&t.o==d.o));db.notes=db.notes.filter(n=>!(n.m==ui.sel&&n.o==d.o));ui.mode=null;ui.edit=false;ui.c=ui.o=ui.err=''});break;
   case'undo':db=JSON.parse(undo);save();ui.mode=null;$('#toast').hidden=true;fix();render();
  }});
document.addEventListener('input',e=>{const i=e.target.id;if(i in{q:1,c:1,o:1,nn:1,tx:1})ui[i]=e.target.value;if(i=='q')$('#hits').innerHTML=hits();if(i in{c:1,o:1,tx:1,nn:1})suggest(i)});
document.addEventListener('mousedown',e=>{if(e.target.closest('.sugs'))e.preventDefault()});
document.addEventListener('focusout',e=>{if(e.target.getAttribute?.('role')=='combobox')closeSugs()});
document.addEventListener('keydown',e=>{const i=e.target;if(i.getAttribute?.('role')!='combobox')return;const l=[...document.querySelectorAll('#'+i.id+'-s [role=option]')],a=l.findIndex(x=>x.getAttribute('aria-selected')=='true');
  if(e.key=='Escape')return closeSugs();
  if(e.key=='Enter'&&a>=0){e.preventDefault();return choose(l[a])}
  if((e.key=='ArrowDown'||e.key=='ArrowUp')&&l.length){e.preventDefault();const n=e.key=='ArrowDown'?(a+1)%l.length:(a<=0?l.length:a)-1;l.forEach((x,k)=>x.setAttribute('aria-selected',String(k==n)));i.setAttribute('aria-activedescendant',l[n].id)}});
document.addEventListener('change',e=>{const p=e.target.dataset.pick;if(p)e.target.checked?ui.picked.add(p):ui.picked.delete(p)});
document.addEventListener('submit',e=>{e.preventDefault();
  if(e.target.id=='fnum'){const o=ord(ui.order),v=ui.nn.trim().replace(/^#/,''),x=db.orders.find(y=>norm(y.num)==norm(v)&&y.id!=o.id);
    ui.err=!v?'Enter a name.':'';if(ui.err)return render();
    if(x){ui.mode='merge';ui.merge=x.id;return render()}
    ui.mode=null;if(v==o.num)return render();return change(`Changed from ${o.num} to ${v}`,()=>{o.num=v})}
  if(e.target.id=='ftag'){let v=ui.tx.trim();ui.err=!v?'Enter a tag.':!ui.picked.size?'Select at least one email.':'';if(ui.err)return render();
    v=db.notes.find(n=>norm(n.x)==norm(v))?.x||v;ui.mode=null;
    return change(`“${v}” added to ${plural(ui.picked.size)}`,()=>ui.picked.forEach(m=>{if(!notesOf(m,ui.order).some(n=>n.x==v))db.notes.push({m,o:ui.order,x:v})}))}
  const name=ui.c.trim(),n=ui.o.trim().replace(/^#/,''),ex=db.orders.find(o=>norm(o.num)==norm(n));
  ui.err=!name?'Enter a customer.':!n?'Enter an order.':ex&&norm(cust(ex.c).name)!=norm(name)?`“${n}” already belongs to ${cust(ex.c).name}.`:'';
  if(ui.err)return render();
  change(`Added to ${name} · ${ex?ex.num:n}`,()=>{let c=db.customers.find(x=>norm(x.name)==norm(name));if(!c)db.customers.push(c={id:db.next++,name});
    let o=ex;if(!o)db.orders.push(o={id:db.next++,num:n,c:c.id});link(ui.sel,o.id);Object.assign(ui,{order:o.id,edit:false,c:'',o:''})})});
document.addEventListener('dragstart',e=>{const x=e.target.closest?.('.drag');if(x){drag={m:x.dataset.m,o:+x.dataset.o};e.dataTransfer.setData('text/plain','x')}});
const clear=()=>document.querySelectorAll('.over').forEach(x=>x.classList.remove('over'));
document.addEventListener('dragover',e=>{clear();const f=e.target.closest?.('[data-drop]');if(f&&drag){e.preventDefault();f.classList.add('over')}});
document.addEventListener('drop',e=>{const f=e.target.closest?.('[data-drop]'),x=drag;drag=null;clear();if(!f||!x)return;e.preventDefault();const to=+f.dataset.drop;
  if(to!=x.o)change('Moved to '+title(ord(to)),()=>{db.tags=db.tags.filter(t=>!(t.m==x.m&&t.o==x.o));link(x.m,to);db.notes.forEach(n=>{if(n.m==x.m&&n.o==x.o)n.o=to})})});
document.addEventListener('dragend',()=>{drag=null;clear()});
window.addEventListener('storage',e=>{if(e.key==store){load();fix();if(document.activeElement?.tagName!='INPUT')render()}});
Office.onReady(info=>{
  if(!info.host){$('#panel').innerHTML='<h2 class="title">OrderDesk</h2><p>Open OrderDesk from an email in Outlook.</p>';return}
  store=(Office.context.partitionKey||'')+'orderdesk.v1.'+Office.context.mailbox.userProfile.emailAddress.toLowerCase();
  load();showItem();
  // fires when the panel is pinned and another email is selected
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged,showItem,()=>{});
});
