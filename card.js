function mountMailCards(m,data,native,claude){
const {clear=[],items=[],projects=[]}=data;
// Only the embedded Mail app redraws after a receipt. Edits belong to this view.
const document=m.ownerDocument;
const memory=native?.state||new Map();
function saved(n){
  if(!memory.has(n))memory.set(n,{});
  return memory.get(n);
}
const labels={sa:'Reply',ar:'Archive',keep:'Keep',deep:'Deep reply',so:'Something else',th:'Start a thread'};
const filled=s=>typeof s==='string'&&s.trim()!=='';
const line=s=>typeof s==='string'?s.trim().replace(/[\r\n\u0085\u2028\u2029][\s\u0085]*/g,' '):'';
const label=d=>line(d.label).replace(/\s+/g,' ');
const quote=s=>JSON.stringify(s).replace(/[\u0085\u2028\u2029]/g,c=>'\\u'+c.charCodeAt(0).toString(16).padStart(4,'0'));
if(!Array.isArray(clear)||!Array.isArray(items)||Boolean(clear.length)===Boolean(items.length))
  throw Error('provide either clear-out rows or reply items');
if(items.length>5)throw Error('split the replies into smaller groups');
const deep=items.some(x=>x.directions!==undefined);
const simple=items.length>0&&!deep;
const compose=native&&items.some(x=>x.compose);
if(compose&&items.length!==1)throw Error('show a new message on its own');
if(!Array.isArray(projects)||!projects.every(filled))throw Error('check the list of projects');
const numbers=new Set();
for(const x of clear.length?clear:items){
  if(!Number.isSafeInteger(x.n)||x.n<1||numbers.has(x.n))
    throw Error('each email needs a unique positive number');
  numbers.add(x.n);
  if(!filled(x.who)||!filled(x.fact)||(clear.length&&!filled(x.when))||typeof x.subject!=='string')
    throw Error('check the sender, fact, date and subject for email '+x.n);
  if([x.on,x.unsub,x.highStakes].some(v=>v!==undefined&&typeof v!=='boolean'))
    throw Error('use true or false for the flags on email '+x.n);
  if(clear.length){
    if(x.highStakes||x.choices||x.drafts||x.directions)throw Error('move email '+x.n+' to a reply card');
  }else checkItem(x);
}
if(simple)items.sort((a,b)=>Number(b.urgent)-Number(a.urgent)||a.wait-b.wait);

function mailTime(at,n){
  const format=/^\d{4}-\d\d-\d\dT(?:[01]\d|2[0-3]):[0-5]\d(?::[0-5]\d(?:\.\d+)?)?(?:Z|[+-](?:[01]\d|2[0-3]):[0-5]\d)$/;
  const time=filled(at)&&format.test(at)?Date.parse(at):NaN;
  if(!Number.isFinite(time)||!new Date(at.slice(0,10)).toISOString().startsWith(at.slice(0,10)))
    throw Error('include the full date, time and offset for email '+n);
  return time;
}
function distinct(options,n){
  const names=options.map(label);
  if(names.some(l=>!l)||new Set(names).size!==names.length)
    throw Error('use distinct labels for the options on email '+n);
}
function checkItem(x){
  const {n,drafts=[],thread}=x;
  if(items.length>1&&(x.highStakes||deep))throw Error('show email '+n+' on its own card');
  if(!Array.isArray(thread)||(!thread.length&&!native)||x.choices!==undefined||x.mail!==undefined)
    throw Error('use the complete thread and the current card format for email '+n);
  for(const msg of thread){
    if(!filled(msg.who)||!filled(msg.text))throw Error('check all messages in email '+n);
    msg.time=mailTime(msg.at,n);
  }
  thread.sort((a,b)=>b.time-a.time);
  if(!Array.isArray(drafts)||drafts.length>3||drafts.some(d=>!filled(d.text))||
     (drafts.length&&![x.to,x.from,x.subject].every(filled))||
     [x.cc,x.bcc,x.files,x.note].some(v=>v!==undefined&&typeof v!=='string'))
    throw Error('check the drafts, addresses, files and subject for email '+n);
  if(drafts.length>1)distinct(drafts,n);
  if(simple){
    if(typeof x.urgent!=='boolean')throw Error('include urgency for email '+n);
    x.wait=x.waitingSince===undefined?(thread[0]?.time??Infinity):mailTime(x.waitingSince,n);
    if(thread.length&&x.wait>thread[0].time)throw Error('check the start of the wait for email '+n);
    if([x.task,x.event].some(v=>v!==undefined&&!filled(v))||
       (x.project!==undefined&&x.project!=='Answering Emails'&&!projects.includes(x.project)))
      throw Error('check the task, event and suggested project for email '+n);
    return;
  }
  const {directions,conflicts=[],selected,wording}=x;
  if(!Array.isArray(directions)||!directions.length||directions.some(d=>!filled(d.line)||
     (d.twoDrafts!==undefined&&typeof d.twoDrafts!=='boolean')||(d.draft!==undefined&&(d.twoDrafts||!filled(d.draft)))||
     label(d).toLowerCase()==='something else'))
    throw Error('describe each direction and leave Something else to the card for email '+n);
  distinct(directions,n);
  if(directions.some(d=>d.draft!==undefined)&&(drafts.length||![x.to,x.from,x.subject].every(filled)))
    throw Error('check the addresses and the prepared replies for email '+n);
  const valid=ids=>Array.isArray(ids)&&new Set(ids).size===ids.length&&
    ids.every(i=>Number.isInteger(i)&&i>=1&&i<=directions.length);
  if(!Array.isArray(conflicts)||conflicts.some(pair=>!valid(pair)||pair.length!==2))
    throw Error('use pairs of direction numbers for conflicts on email '+n);
  if(drafts.length){
    if(!valid(selected)||(wording!==undefined&&!filled(wording))||
       (!selected.length&&!filled(wording))||conflicts.some(pair=>pair.every(i=>selected.includes(i))))
      throw Error('match the draft to the chosen directions for email '+n);
    if(wording&&drafts.some(d=>selected.length?!d.text.includes(wording):d.text!==wording))
      throw Error('preserve the supplied wording exactly for email '+n);
  }else if(selected!==undefined||wording!==undefined){
    throw Error('show choices unselected until a draft is requested for email '+n);
  }
}
function h(tag,props={},...children){
  const e=document.createElement(tag);
  for(const [k,v] of Object.entries(props))k in e?e[k]=v:e.setAttribute(k,v);
  e.append(...children.filter(x=>x!=null));
  return e;
}
const note=h('div',{className:'s',role:'status'});
const out=h('textarea',{className:'p',hidden:true,readOnly:true,'aria-label':'Choices to copy',
  onfocus(event){event.currentTarget.select()}});
const button=h('button',{type:'button',className:clear.length?'apply':simple?'submit-board':'deep-primary',
  onclick:submit},clear.length?'Apply choices':simple?'Submit board':'Show draft');
let locked=false;
let resume=()=>changed();
function changed(error=''){
  out.hidden=true;
  button.disabled=locked||Boolean(native?.preview);
  note.textContent=error+(out.value?' Check the message box for earlier choices before sending.':'');
}
function list(ns){
  const ranges=[];
  for(const n of ns){
    const last=ranges.at(-1);
    if(last&&last[1]===n-1)last[1]=n;
    else ranges.push([n,n]);
  }
  return ranges.map(([a,b])=>a===b?a:a+(b===a+1?', ':' to ')+b).join(', ');
}

function showSweep(){
  const unsub=clear.some(x=>x.unsub);
  const digits=clear.reduce((n,x)=>Math.max(n,String(x.n).length),2);
  const tally=h('span',{className:'sweep-counts','aria-live':'polite'});
  const totals=h('div',{className:'s',style:'text-align:right;margin-top:6px'});
  const sweep=h('div',{className:unsub?'sweep with-unsub':'sweep',style:'--num:'+digits+'ch'},
    h('div',{className:'sweep-head'},h('strong',{},'Archive sweep · '+clear.length),tally),
    h('div',{className:'s'},'Select a description for details.',unsub?' Unsub also archives.':''));
  const counts={Archive:0,Keep:0,Unsubscribe:0};
  const verbs={Archive:'archiving',Keep:'keeping',Unsubscribe:'unsubscribing'};
  function count(){
    tally.textContent=Object.keys(counts).filter(k=>counts[k]).map(k=>counts[k]+' '+verbs[k]).join(' · ');
    totals.textContent=tally.textContent;
  }
  const rows=clear.map((x,i)=>{
    if(x.group&&x.group!==clear[i-1]?.group)sweep.append(h('div',{className:'g'},x.group));
    const details=h('details',{},
      h('summary',{},h('span',{className:'num'},x.n),
        h('span',{className:'who',title:x.who},x.who),h('span',{className:'fact',title:x.fact},x.fact)),
      h('div',{className:'expanded exact'},h('div',{},x.who+' · '+x.when),h('div',{},x.subject),
        h('div',{},x.fact),x.about&&h('div',{className:'s'},x.about)));
    const row={n:x.n,choice:native&&x.choice==='unsubscribe'&&x.unsub?'Unsubscribe':
      x.on===false||(native&&x.choice==='keep')?'Keep':'Archive'};
    const state=saved(x.n);
    details.open=!!state.expanded;
    details.ontoggle=()=>{state.expanded=details.open};
    counts[row.choice]++;
    const actions=h('div',{className:'sweep-actions',role:'group','aria-label':'Choices for '+x.n+', '+x.who});
    for(const name of x.unsub?['Keep','Archive','Unsubscribe']:['Keep','Archive']){
      actions.append(h('button',{type:'button',className:name==='Unsubscribe'?'unsub':'',
        'aria-label':name+' '+x.n+', '+x.who,'aria-pressed':String(name===row.choice),
        onclick(event){
          if(row.choice===name)return;
          counts[row.choice]--;
          row.choice=name;
          counts[name]++;
          for(const b of actions.children)b.setAttribute('aria-pressed',String(b===event.currentTarget));
          count();
          changed();
          native?.change?.(sweepChoices());
        }
      },name==='Unsubscribe'?'Unsub':name));
    }
    sweep.append(h('div',{className:'sweep-row'},details,actions));
    return row;
  });
  count();
  if(rows.length>15)sweep.append(totals);
  m.append(sweep);
  return rows;
}
const rows=clear.length?showSweep():[];
const sweepChoices=()=>rows.map(({n,choice})=>({n,choice:choice.toLowerCase()}));

const counts=h('span',{className:'counts','aria-live':'polite'});
if(simple)m.append(h('div',{className:'simple-head'},compose?'New message':'Simple replies',counts));
const cards=[];
function tally(){
  const totals=new Map();
  function add(key){totals.set(key,(totals.get(key)||0)+1)}
  for(const card of cards){
    add(card.choice||'pending');
    for(const key of card.extras)add(key);
  }
  const names={sa:['reply','replies'],ar:['archive'],keep:['keep'],deep:['deep reply','deep replies'],
    so:['request'],th:['thread'],task:['task'],event:['event'],pending:['undecided','undecided']};
  counts.textContent=Array.from(totals,([key,n])=>{
    const [one,many=one+'s']=names[key];
    return n+' '+(n===1?one:many);
  }).join(' · ');
}
// Use local calendar dates for "Yesterday", including across daylight saving time.
const clock=new Intl.DateTimeFormat('en-US',{timeZone:'America/New_York',weekday:'short',
  month:'numeric',day:'numeric',year:'numeric',hour:'numeric',minute:'2-digit',hour12:true});
function parts(ms){
  const p=Object.fromEntries(clock.formatToParts(ms).map(({type,value})=>[type,value]));
  p.dayKey=Date.UTC(+p.year,p.month-1,+p.day);
  return p;
}
const today=parts(Date.now());
function stamp(ms,full=false){
  const p=parts(ms);
  const time=p.hour+':'+p.minute+' '+p.dayPeriod.toLowerCase();
  if(!full&&today.dayKey===p.dayKey)return time;
  if(!full&&today.dayKey-p.dayKey===86400000)return 'Yesterday · '+time;
  const month='Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ')[p.month-1];
  return p.weekday+', '+month+' '+p.day+(p.year===today.year?'':', '+p.year)+' · '+time;
}

function threadCard(x){
  const {n,thread}=x;
  const card=h('article',{'aria-label':x.who,'data-n':n});
  const state=saved(n);
  const latest=thread[0],time=latest?h('time',{dateTime:latest.at},stamp(latest.time)):h('time',{},x.when||'');
  const synopsis=h('div',{className:'synopsis'},x.fact);
  const exchange=h('div',{className:'exchange',id:'thread-'+n,hidden:true},
    latest&&latest.who!==x.who?h('div',{className:'byline'},h('strong',{},latest.who)):null,
    h('div',{className:'latest exact'},latest?.text??x.original??''));
  for(const msg of thread.slice(1)){
    exchange.append(h('div',{className:'older'},
      h('div',{className:'byline'},h('strong',{},msg.who),h('time',{dateTime:msg.at},stamp(msg.time,true))),
      h('div',{className:'exact'},msg.text)));
  }
  const mark=h('span',{className:'mark','aria-hidden':'true'},'+');
  const expand=h('button',{type:'button',className:'expand','aria-controls':exchange.id,
    onclick(){toggle(exchange.hidden)}},mark,latest?(x.excerpt?'Thread excerpts':'Full thread')+' ('+thread.length+')':'Original message');
  function toggle(open){
    state.expanded=open;
    exchange.hidden=!open;
    synopsis.hidden=open;
    if(latest)time.textContent=stamp(latest.time,open);
    mark.textContent=open?'−':'+';
    expand.setAttribute('aria-expanded',String(open));
  }
  toggle(Boolean(state.expanded&&(latest||x.original)));
  card.append(h('div',{className:'sender'},
    h('div',{className:'identity'},simple?h('span',{className:'s'},n+'  '):null,h('strong',{},x.who),
      h('span',{className:'subject exact'},'  ·  '+(x.subject||'(no subject)'))),time),
    synopsis,exchange);
  if(latest||x.original)synopsis.before(expand);
  if(x.hasDraft)card.append(h('div',{className:'unsent s'},'An unsent Gmail draft is already on this thread.'));

  return card;
}

const edited=e=>e.value!==e.defaultValue;
function draftEditor(x,onEdit,tabs=true){
  const {n,drafts=[]}=x;
  const state=saved(n);
  let version=state.version=state.version??0;
  const recipients=line(x.to)+(line(x.cc)?' (cc '+line(x.cc)+')':'')+
    (line(x.bcc)?' (bcc '+line(x.bcc)+')':'');
  const envelope=h('div',{className:'s exact envelope'},
    'To '+recipients+' · From '+(x.from||'')+(x.files?' · Files '+x.files:''));
  const editor=h('div',{});
  const editors=drafts.map((d,i)=>h('textarea',{rows:2,hidden:tabs&&i!==version,defaultValue:d.text.replace(/\r\n?/g,'\n'),
    'data-share-edit':'reply-'+n+'-'+(i+1),'aria-label':'Reply to '+x.who+(d.label?', '+d.label:''),
    oninput(event){state.edits[i]=event.currentTarget.value;onEdit(false)}}));
  editors.forEach((e,i)=>{if(state.edits?.[i]!==undefined)e.value=state.edits[i]});
  state.edits=editors.map(e=>e.value);
  if(tabs&&drafts.length>1){
    const versions=drafts.map((d,i)=>h('button',{'aria-pressed':String(i===version),onclick(){
      if(version===i)return;
      version=state.version=i;
      editors.forEach((e,j)=>e.hidden=j!==i);
      versions.forEach((b,j)=>b.setAttribute('aria-pressed',String(j===i)));
      onEdit(true);
    }},d.label));
    editor.append(h('div',{className:'b',role:'group','aria-label':'Draft versions'},...versions));
  }
  if(tabs)editor.append(...editors);
  const pick=i=>{version=state.version=i};
  const omitted=send=>editors.some((e,i)=>edited(e)&&(!send||i!==version));
  function send(own){
    const e=editors[version];
    const text=own??e.value;
    if(!text.trim())throw Error('Reply '+n+' is empty.');
    if(native)return {n,choice:'sa',text};
    const body=own!==undefined||edited(e)?'Text for reply '+n+':\n'+text:undefined;
    const end=' and archive it'+(body?', using my text below.':'.');
    const variant=own===undefined&&(drafts.length>1||!tabs)?', the '+quote(label(drafts[version]))+' version,':'';
    let action='Send reply '+n+variant+' to '+recipients+end;
    if(action.length>600)action='Send reply '+n+(tabs?', version '+(version+1)+',':variant)+' to the recipients shown for '+n+end;
    return {n,action,body,omitted:omitted(own===undefined)};
  }
  return {editor,editors,envelope,pick,omitted,send,text:()=>editors[version].value};
}
function showSimple(x){
  const {n,drafts=[]}=x;
  const card=threadCard(x);
  const state=saved(n);
  if(!('choice' in state))state.choice=['ar','keep','deep','so'].includes(x.pick)&&(x.pick!=='so'||filled(x.note))?x.pick:null;
  state.extras??=new Set();
  cards.push(state);
  const reply=draftEditor(x,switched=>{
    if(switched)state.choice=null;
    sync();changed();
  });
  const editor=h('div',{},reply.envelope,reply.editor);
  const request=h('textarea',{rows:2,defaultValue:(x.note||'').replace(/\r\n?/g,'\n'),
    placeholder:'What would you like me to do?', 'data-share-edit':'request-'+n,
    'aria-label':'Request for '+x.who,oninput(){state.request=request.value;changed()}});
  if(state.request!==undefined)request.value=state.request;
  const project=h('select',{'aria-label':'Project for '+x.who,onchange(){state.project=project.value;changed()}},
    h('option',{value:'',disabled:true,selected:true},'Choose a project…'));
  const destinations=new Set(['Answering Emails',x.project,...projects]);
  for(const name of destinations)if(name)project.append(h('option',{value:name},name+(name===x.project?' (suggested)':'')));
  if(state.project)project.value=state.project;
  const picker=h('label',{className:'project'},'Which project?',project);
  const actions=h('div',{className:'decisions',role:'group','aria-label':'Action for '+x.who});
  const keys=compose?['keep']:['ar','keep','deep','so','th'];
  if(drafts.length)keys.unshift('sa');
  const buttons=keys.map(key=>h('button',{type:'button',onclick(){
    state.choice=state.choice===key?null:key;
    sync();changed();
    if(state.choice==='th')project.focus();
    if(state.choice==='so')request.focus();
  }},compose&&key==='sa'?'Send':labels[key]));
  actions.append(...buttons);
  const unsent=h('div',{className:'unsent s'});
  card.append(editor,request,actions,picker,unsent);
  const additions=h('div',{className:'additions'});
  for(const [key,name] of [['task','Task'],['event','Event']]){
    if(!x[key])continue;
    const active=state.extras.has(key);
    const details=h('div',{className:'selection exact',hidden:!active},h('b',{},name+' · '),x[key]);
    const extra=h('button',{type:'button','aria-pressed':String(active),onclick(){
      const on=details.hidden;
      if(on)state.extras.add(key);
      else state.extras.delete(key);
      details.hidden=!on;
      extra.textContent=(on?'✓ ':'+ ')+name;
      extra.setAttribute('aria-pressed',String(on));
      sync();changed();
    }},(active?'✓ ':'+ ')+name);
    additions.append(extra);
    card.append(details);
  }
  if(additions.childElementCount)actions.append(additions);
  function omitted(){
    return reply.omitted(state.choice==='sa')||
      (state.choice!=='so'&&edited(request)&&filled(request.value));
  }
  function sync(){
    const c=state.choice;
    buttons.forEach((b,i)=>b.setAttribute('aria-pressed',String(keys[i]===c)));
    editor.hidden=!drafts.length||Boolean(c&&c!=='sa');
    request.hidden=c!=='so';
    picker.hidden=c!=='th';
    unsent.textContent=omitted()?'Unselected edits will stay unsent.':'';
    tally();
  }
  sync();
  m.append(card);
  return function read(){
    const who=n+' ('+line(x.who)+')';
    const {choice,extras}=state;
    if(!choice&&(omitted()||extras.size))throw Error('Choose an action for '+n+' before submitting.');
    let action,body;
    if(choice==='sa'){
      const draft=reply.send();
      if(native)return {...draft,extras:[...extras]};
      ({action,body}=draft);
    }
    if(choice==='ar')action='Archive '+who+'.';
    if(choice==='keep')action='Keep '+who+' in the inbox.';
    if(choice==='deep')action='Move '+who+' to Deep replies.';
    if(choice==='so'){
      if(!request.value.trim())throw Error('Say what to do for '+n+'.');
      action='Request for '+who+(edited(request)?', in my words: ':', as suggested: ')+quote(request.value.trim());
    }
    if(choice==='th'){
      if(!project.value)throw Error('Choose a project for '+n+'.');
      action='Start a thread for '+who+' in '+quote(project.value)+' and keep the email in the inbox.';
    }
    if(native)return {n,choice,extras:[...extras],...(choice==='th'&&{project:project.value}),
      ...(choice==='so'&&{request:request.value.trim()})};
    if(extras.has('task'))action+='\nAdd the task for '+n+': '+quote(x.task);
    if(extras.has('event'))action+='\nApply the calendar change for '+n+': '+quote(x.event);
    return {n,action,body,omitted:omitted()};
  };
}
function showDirections(x){
  const {n,directions,selected=[],conflicts=[],wording=''}=x;
  // A direction can carry its finished reply, so picking it is enough to send.
  const written=directions.flatMap((d,i)=>d.draft===undefined?[]:[i+1]);
  const reply=written.length?draftEditor({...x,drafts:written.map(i=>({label:directions[i-1].label,text:directions[i-1].draft}))},
    ()=>sync(),false):x.drafts?.length?draftEditor(x,()=>sync()):null;
  const state=saved(n);
  let stage=reply&&!written.length&&state.stage!=='choose'?'draft':'choose';
  const step=h('span',{className:'s'});
  const card=h('section',{className:'deep','aria-label':'Deep reply'},
    h('div',{className:'row'},h('strong',{className:'title'},'Deep reply'),step),threadCard(x));
  const choices=h('div',{role:'group','aria-labelledby':'question'},
    h('div',{id:'question',className:'question'},'What should the reply offer?'));
  function direction(name,description,checked){
    const box=h('input',{type:'checkbox',checked,onchange(){
      // Picking a reply that cannot go with the current one replaces it.
      const id=boxes.indexOf(box)+1;
      if(written.length&&id&&box.checked)
        for(const pair of conflicts)if(pair.includes(id))boxes[pair.find(i=>i!==id)-1].checked=false;
      sync();
      // Scrolling to the new field can put Keep under a second click.
      if(box===custom&&box.checked)own.focus({preventScroll:true});
    }});
    choices.append(h('label',{className:'direction'},box,h('span',{},h('b',{},name),
      description?h('small',{},description):null)));
    return box;
  }
  const panels=[];
  const boxes=directions.map((d,i)=>{
    const box=direction(label(d),d.line,(state.selected??selected).includes(i+1));
    const at=written.indexOf(i+1);
    if(at>=0)choices.append(panels[at]=h('div',{className:'prepared'},reply.envelope.cloneNode(true),reply.editors[at]));
    return box;
  });
  const custom=direction('Something else','',state.custom??Boolean(wording));
  const own=h('textarea',{rows:2,defaultValue:wording,'aria-label':'Wording for '+x.who,
    'data-share-edit':'wording-'+n,oninput:sync});
  const caption=h('span',{});
  if(state.wording!==undefined)own.value=state.wording;
  const field=h('label',{className:'wording s'},caption,own);
  const ownEnvelope=written.length?reply.envelope.cloneNode(true):null;
  if(ownEnvelope)choices.append(ownEnvelope);
  choices.append(field);
  const picked=h('strong',{className:'picked'});
  const change=h('button',{type:'button',onclick:()=>show('choose')},'Change directions');
  // Keep pointer and keyboard focus on the left control across both views.
  // Only a separate click on the right can submit the reviewed reply.
  const review=h('button',{type:'button',onclick:event=>{
    if(event.detail>1||locked)return;
    show(stage==='draft'?'review':'draft');
  }});
  const keep=h('button',{type:'button',disabled:Boolean(native?.preview),onclick:()=>{
    if(stage==='choose'&&!locked)submit(true);
  }},'Keep');
  const letter=h('div',{className:'letter exact'});
  const writing=h('div',{className:'writing'},h('div',{className:'row'},picked,change),
    ...(reply&&!written.length?[reply.envelope,reply.editor]:[]),letter);
  card.append(choices,writing,h('div',{className:'row foot'},note,keep,review,button),out);
  m.append(card);

  // The direction numbers refer to the order on this card, never to email IDs.
  const chosen=()=>boxes.flatMap((box,i)=>box.checked?[i+1]:[]);
  const prepared=()=>{const ids=chosen();return ids.length===1&&!custom.checked?written.indexOf(ids[0]):-1};
  // Edits to the picked replies go along with a request to combine them.
  const kept=ids=>ids.filter(i=>written.includes(i)&&edited(reply.editors[written.indexOf(i)]));
  const current=ids=>reply&&!written.length&&ids.length===selected.length&&ids.every(i=>selected.includes(i))&&
    custom.checked===Boolean(wording)&&(!custom.checked||own.value===own.defaultValue);
  const two=ids=>ids.length===1&&!custom.checked&&directions[ids[0]-1].twoDrafts;
  const conflict=ids=>conflicts.find(pair=>pair.every(i=>ids.includes(i)));
  function show(next){
    // The read-only letter is usually shorter than the draft and its controls.
    writing.style.minHeight=next==='review'?writing.getBoundingClientRect().height+'px':'';
    stage=next;
    sync();
  }
  resume=()=>show(stage==='review'?'draft':stage);
  function sync(){
    changed();
    Object.assign(state,{stage,selected:chosen(),wording:own.value,custom:custom.checked});
    const choosing=stage==='choose',reviewing=stage==='review';
    choices.hidden=!choosing;
    keep.hidden=!choosing;
    writing.hidden=choosing;
    change.hidden=reviewing;
    review.hidden=choosing;
    review.className=stage==='draft'?'review deep-primary':'review';
    button.hidden=stage==='draft';
    button.classList.toggle('deep-primary',!button.hidden);
    letter.hidden=!reviewing;
    note.classList.remove('issue');
    if(choosing){
      step.textContent=written.length&&!chosen().length&&!custom.checked?'Pick one, or combine':boxes.length===1?'Choose a direction':'Choose one or more';
      const ids=chosen(),count=ids.length+Number(custom.checked);
      const pair=conflict(ids);
      field.hidden=!custom.checked;
      caption.textContent=ids.length?'Wording to add to the reply':'Your wording';
      own.placeholder=ids.length?'Write the extra text exactly as you’d like it to appear':'Write your reply here';
      // With the addresses on this card, a reply he writes himself can go as typed.
      const ownReply=written.length&&custom.checked&&!ids.length;
      if(ownEnvelope)ownEnvelope.hidden=!ownReply;
      if(ownReply){
        caption.textContent='Goes exactly as you write it. To ask for a different draft, type in the chat instead.';
        step.textContent='Write your reply';
        note.textContent=reply.omitted(false)?'Other edits stay unsent.':'';
      }
      const at=prepared();
      panels.forEach((panel,i)=>panel.hidden=i!==at);
      if(at>=0){
        reply.pick(at);
        step.textContent='Edit if you like';
        note.textContent=reply.omitted(true)?'Other edits stay unsent.':'';
        button.textContent='Reply & archive';
        button.disabled=Boolean(native?.preview)||!filled(reply.text());
        return;
      }
      if(pair){
        note.textContent='Choose either “'+label(directions[pair[0]-1])+'” or “'+label(directions[pair[1]-1])+'”.';
        note.classList.add('issue');
      }else if(count>1)note.textContent=count+' selected'+(written.length?', needs a new draft':'')+(kept(ids).length?' with your edits':'');
      button.disabled=Boolean(native?.preview)||!count||Boolean(pair)||(custom.checked&&!filled(own.value));
      button.textContent=current(ids)?'Back to draft':count>1?'Show combined draft':
        custom.checked?'Review my wording':two(ids)?'Show two drafts':written.length&&!count?'Reply & archive':'Show draft';
      if(ownReply)button.textContent='Reply & archive';
      return;
    }
    step.textContent=reviewing?'Review reply':'Review the draft';
    picked.textContent=reviewing?x.subject:selected.map(i=>label(directions[i-1])).join(' + ')||'Your wording';
    reply.editor.hidden=reviewing;
    if(reviewing)letter.textContent=reply.text();
    review.textContent=reviewing?'Back to draft':'Review reply';
    review.disabled=!reviewing&&(Boolean(native?.preview)||!filled(reply.text()));
    button.textContent='Reply & archive';
    button.disabled=!reviewing||Boolean(native?.preview)||!filled(reply.text());
    note.textContent=reviewing?'':reply.omitted(true)?'Other edits stay unsent.':'Unsent draft';
  }
  // A double click or held key on Review must never also select Reply & archive.
  review.onkeydown=button.onkeydown=event=>{if(event.repeat&&event.key==='Enter')event.preventDefault()};
  button.onclick=event=>{
    if(button.disabled||event.detail>1)return;
    if(stage==='choose'&&current(chosen()))return show('draft');
    return submit();
  };
  sync();
  return function read(){
    if(stage==='review'){
      if(letter.textContent!==reply.text())throw Error('Check the revised draft before sending.');
      return reply.send();
    }
    const ids=chosen();
    if(stage==='choose'&&prepared()>=0)return reply.send();
    if(stage==='choose'&&written.length&&custom.checked&&!ids.length)return reply.send(own.value);
    if(stage!=='choose'||conflict(ids)||(!ids.length&&!custom.checked)||(custom.checked&&!filled(own.value)))
      throw Error('Check your directions first.');
    if(native)return {n,choice:'draft',selected:ids,...(custom.checked&&{wording:own.value}),
      edits:kept(ids).map(i=>({direction:i,text:reply.editors[written.indexOf(i)].value}))};
    const names=ids.map(i=>quote(label(directions[i-1])));
    const who=n+' ('+line(x.who)+')';
    let action=two(ids)?'Write two drafts for reply '+who:'Write reply '+who;
    if(names.length)action+=' as '+names.join(' combined with ');
    if(custom.checked)action+=(names.length?', including my exact wording: ':' using only my exact wording: ')+quote(own.value);
    action+='.';
    for(const i of kept(ids))action+=' Keep my edits to '+quote(label(directions[i-1]))+': '+quote(reply.editors[written.indexOf(i)].value)+'.';
    return {n,action,draftRequest:true,omitted:written.some((i,at)=>!ids.includes(i)&&edited(reply.editors[at]))};
  };
}
const reviews=items.length?items.map(simple?showSimple:showDirections):[];
function prepare(){
  if(native){
    const choices=rows.length?sweepChoices():reviews.map(read=>read());
    if(!choices.some(x=>x.choice))throw Error('Choose something for at least one email first.');
    return choices;
  }
  if(rows.length){
    const groups={'Archive':[],'Unsubscribe and archive':[],'Keep':[]};
    for(const {n,choice} of rows)groups[choice==='Unsubscribe'?'Unsubscribe and archive':choice].push(n);
    const lines=Object.entries(groups).filter(([,ns])=>ns.length).map(([verb,ns])=>verb+' '+list(ns)+'.');
    return {message:lines.join('\n')};
  }
  const actions=[],bodies=[],pending=[],unsent=[];
  for(const read of reviews){
    const {n,action,body,omitted,draftRequest}=read();
    if(draftRequest)return {message:action,draftRequest:true,warning:omitted?'Edits to the other replies are omitted. ':''};
    if(action)actions.push(action);
    else pending.push(n);
    if(body)bodies.push(body);
    if(omitted)unsent.push(n);
  }
  if(!actions.length)throw Error('Choose something for at least one email first.');
  if(pending.length)actions.push('No decision yet on '+list(pending)+'.');
  return {message:[actions.join('\n'),...bodies].join('\n\n'),
    warning:unsent.length?'Some edits to '+list(unsent)+' are omitted. ':''};
}
// Works while the click is being handled, before the text goes to the chat box.
function copy(text){
  const box=h('textarea',{value:text,style:'position:absolute;opacity:0'});
  m.append(box);
  box.select();
  try{return document.execCommand('copy')}catch{return false}finally{box.remove()}
}
// The Claude widget cannot see the chat box. Even a normal return from the
// host can mean that an earlier note stayed there and nothing was inserted.
async function stageInChat({message,warning='',draftRequest},unlock){
  const text='Card '+data.cardRef+'\n'+message;
  const empty=h('input',{type:'checkbox'});
  const retry=h('button',{type:'button',disabled:true},'Retry');
  const edit=h('button',{type:'button',disabled:true},'Edit choices');
  const panel=h('details',{className:'recover',hidden:true},
    h('summary',{},'Missing? Show text or revise'),
    h('div',{className:'s'},'Keep any existing note. Copy the text below if needed.'),
    out,h('label',{},empty,' I haven’t sent this and the message box is empty.'),
    h('div',{className:'b'},retry,edit));
  m.setAttribute('data-staged','');
  m.append(panel);
  out.value=text;
  out.hidden=false;
  const reset=()=>{empty.checked=false;retry.disabled=edit.disabled=true};
  empty.onchange=()=>{retry.disabled=edit.disabled=!empty.checked};
  panel.ontoggle=()=>{if(!panel.open)reset()};
  edit.onclick=()=>{
    if(edit.disabled||!empty.checked)return;
    reset();
    m.removeAttribute('data-staged');
    panel.remove();
    out.hidden=true;
    out.value='';
    unlock();
    resume();
    note.textContent='Use only the revised message.';
  };
  retry.onclick=()=>{
    if(retry.disabled||!empty.checked)return;
    retry.hidden=true;
    attempt();
  };
  async function attempt(){
    reset();
    panel.hidden=true;
    button.textContent='Preparing…';
    const copied=copy(text);
    const post=claude?.();
    const info=(draftRequest?'Draft request only. ':'')+warning;
    if(!post){
      button.textContent='Copy into chat';
      note.textContent='Claude is unavailable. Nothing was submitted. Copy the text into an empty message box. '+info;
      retry.hidden=true;
      panel.open=true;
    }else try{
      if(await post(text)===false)throw Error();
      button.textContent='Check chat';
      note.textContent=info+(copied?'Also copied. If the message box lacks it, paste it there. ':'')+
        'Press Send only if the text matches your choices.';
      panel.open=false;
    }catch{
      button.textContent='Transfer unconfirmed';
      note.textContent='Check the conversation and the message box before doing anything else. '+info;
      panel.open=true;
    }
    panel.hidden=false;
  }
  await attempt();
}
async function submit(keepOnly=false){
  const keeping=deep&&keepOnly===true;
  if(locked||(!keeping&&button.disabled)||native?.preview)return;
  let result;
  try{
    const x=items[0];
    result=keeping?(native?[{n:x.n,choice:'keep'}]:{message:'Keep '+x.n+' ('+line(x.who)+') in the inbox.'}):prepare();
  }catch(e){changed(e.message);return}
  const label=button.textContent;
  const disabled=button.disabled;
  const controls=m.querySelectorAll('button:enabled:not(.expand),select:enabled,input:enabled');
  const fields=m.querySelectorAll('textarea:not(.p):not([readonly])');
  locked=button.disabled=true;
  for(const control of controls)control.disabled=true;
  for(const field of fields)field.readOnly=true;
  note.textContent='';
  if(!native)return stageInChat(result,()=>{
    for(const control of controls)control.disabled=false;
    for(const field of fields)field.readOnly=false;
    locked=false;
    button.textContent=label;
    button.disabled=disabled;
  });
  button.textContent='Submitting…';
  try{
    await native.submit(result);
  }catch{
    button.textContent='Submission unconfirmed';
    note.textContent='Check the result in Mail before taking any further action.';
  }
}
if(native?.preview)button.disabled=true;
if(simple)m.append(h('div',{className:'simple-foot'},button,h('span',{className:'s'},
  !native?'Reply sends and archives when you submit in chat.':compose?'Send delivers on submit.':'Reply sends and archives on submit.')),note,out);
if(clear.length)m.append(h('div',{style:'margin-top:12px'},button,note,out));
}
// A card posted in Claude loads this file and supplies only its emails.
function mailCard(check,data){
  const m=document.getElementById('m');
  const err=document.getElementById('err');
  try{
    if(!/^[0-9a-f]{10}$/.test(data.cardRef))throw Error('regenerate with the current card helper');
    let a=1,b=0;
    for(const byte of new TextEncoder().encode(JSON.stringify(data))){a=(a+byte)%65521;b=(b+a)%65521}
    if(65536*b+a!==check)throw Error('the copy differs from the prepared card');
    const style=document.createElement('style');
    style.textContent="#m{\n  --text-primary:light-dark(#262520,#eeede8);--text-secondary:light-dark(#555650,#c8c7bf);\n  --surface-1:light-dark(#f6f6f3,#32322e);--surface-2:light-dark(#fff,#232321);\n  --border:light-dark(#dadbd5,#484844);--border-strong:light-dark(#c7c8c1,#666662);\n  --text-accent:light-dark(#2855a5,#accbff);--text-warning:light-dark(#805014,#f5cf8c);\n  accent-color:var(--text-primary)\n}\n#m{overflow-wrap:anywhere;font-size:14px;line-height:1.5;color:var(--text-primary)}\n#m :focus-visible{outline-color:var(--text-primary)}\n#m[data-inline] :is(.sweep-head,.simple-head,.deep>.row:first-child){padding-right:36px}\n#m .sweep{container-type:inline-size;font-size:13px;line-height:1.4;font-variant-numeric:tabular-nums}\n#m .sweep-head{display:flex;align-items:baseline;justify-content:space-between;flex-wrap:wrap;gap:3px 12px;margin-bottom:4px}\n#m .sweep-head strong{font-size:14px;font-weight:600}\n#m .sweep-counts{color:var(--text-secondary)}\n#m .g{font-size:12px;font-weight:600;color:var(--text-secondary);margin:12px 0 3px}\n#m .sweep-row{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:3px 10px;align-items:start;border-bottom:1px solid var(--border,#ccc);padding:3px 0}\n#m .sweep-row summary{display:grid;grid-template-columns:var(--num) clamp(7em,16cqi,12em) minmax(0,1fr);align-items:center;gap:8px;min-height:24px;list-style:none;cursor:pointer}\n#m .sweep-row summary::-webkit-details-marker{display:none}\n#m .sweep-row summary:hover .fact,#m .sweep-row details[open] .fact{text-decoration:underline;text-underline-offset:3px}\n#m .num{font-size:11px;text-align:right;color:var(--text-secondary)}\n#m .who,#m .fact{overflow:hidden;white-space:nowrap;text-overflow:ellipsis}\n#m .who{color:var(--text-secondary);font-weight:700}\n#m .fact{font-size:clamp(12.5px,1.9cqi,13px)}\n#m .expanded{margin:4px 0 5px calc(var(--num) + 8px);line-height:1.5}\n#m .sweep-actions{display:grid;grid-template-columns:3.7em 4.9em;gap:4px;font-size:12px}\n#m .with-unsub .sweep-actions{grid-template-columns:3.7em 4.9em 4.3em}\n#m .sweep-actions button{display:grid;place-items:center;box-sizing:border-box;min-width:0;width:100%;height:24px;min-height:24px;padding:0!important;margin:0;font-family:inherit;font-size:inherit!important;line-height:1!important;white-space:nowrap;cursor:pointer;color:var(--text-secondary);background:transparent;border:1px solid var(--border,#ccc);border-radius:5px}\n#m .sweep-actions button:hover{border-color:var(--text-secondary,currentColor)}\n#m .sweep-actions button[aria-pressed=true]{background:var(--surface-1,rgba(127,127,127,.1));border-color:currentColor;box-shadow:inset 0 0 0 .5px currentColor;color:var(--text-primary,inherit);font-weight:600}\n#m .sweep-actions .unsub[aria-pressed=true]{color:var(--text-accent)}\n#m .apply{border:0;border-radius:7px;padding:7px 15px;font-weight:600}\n#m .apply:enabled{background:var(--text-primary)!important;color:var(--surface-2)!important}\n#m .apply:disabled{background:var(--surface-1,ButtonFace);color:var(--text-secondary,ButtonText)}\n@container(max-width:500px){\n  #m .sweep-row{grid-template-columns:minmax(0,1fr);padding:5px 0}\n  #m .sweep-actions{justify-self:end}\n  #m .sweep-row summary{grid-template-columns:var(--num) 27% minmax(0,1fr)}\n}\n#m .s{font-size:12px;color:var(--text-secondary)}\n#m .exact{white-space:pre-wrap}\n#m textarea{width:100%;box-sizing:border-box;font:inherit;line-height:1.5;padding:8px 10px;margin:6px 0;resize:vertical;field-sizing:content;min-height:4.5em}\n#m .b{display:flex;flex-wrap:wrap;gap:6px;margin:6px 0 0}\n#m button{font-size:13px;min-height:36px}\n#m .p{margin:8px 0 0;border-radius:8px;background:var(--surface-1);color:var(--text-primary);font-size:13px}\n#m[data-staged] .simple-foot .s,#m[data-staged] .deep .foot button:not(.deep-primary){display:none}\n#m .recover{margin-top:7px;font-size:13px;line-height:1.5}\n#m .recover summary{cursor:pointer;color:var(--text-secondary)}\n#m .recover label{display:block;margin:8px 0}\n#m .recover .p{min-height:5em;overflow:auto}\n#m .recover button{font:inherit;border:1px solid var(--border-strong);border-radius:7px;background:var(--surface-2);color:var(--text-primary);padding:5px 9px}\n#m .recover button:disabled{opacity:.55}\n#m [hidden]{display:none!important}\n#m .simple-head,#m .sender,#m .byline,#m .decisions,#m .simple-foot,#m .project{display:flex;align-items:baseline;gap:5px 8px;flex-wrap:wrap}\n#m .sender,#m .simple-head,#m .byline{justify-content:space-between}\n#m .simple-head{font-size:15px;font-weight:500;margin-bottom:14px}\n#m .counts{font-size:13px;color:var(--text-secondary)}\n#m article{container-type:inline-size;padding:14px 16px;margin-bottom:12px;border:1px solid var(--border-strong,#ccc);border-radius:13px;background:var(--surface-2)}\n#m .identity{min-width:0;flex:1}\n#m .identity strong{font-size:16px;font-weight:500}\n#m .subject,#m time,#m .synopsis,#m .older{color:var(--text-secondary)}\n#m time{white-space:nowrap;font-size:13px}\n#m article button,#m article select,#m .submit-board{font:inherit;font-size:13px;line-height:19px;min-height:33px;padding:6px 11px;margin:0;color:var(--text-secondary);background:var(--surface-2,Canvas);border:1px solid var(--border-strong,#ccc);border-radius:8px;white-space:nowrap}\n/* Claude supplies its own button colors and padding inside inline visuals. */\n#m .decisions>button[aria-pressed=true],#m article .b button[aria-pressed=true]{font-weight:500;color:var(--surface-2)!important;background:var(--text-primary)!important;border-color:var(--text-primary)!important}\n#m article button:not(:disabled):hover,#m .submit-board:not(:disabled):hover{border-color:var(--text-primary,currentColor)}\n#m article .expand{display:block;border:0!important;background:transparent!important;min-height:26px;padding:2px 0!important;margin:1px 0 2px;line-height:22px}\n#m article .expand:hover{text-decoration:underline;text-underline-offset:3px}\n#m .mark{display:inline-block;font-size:17px;width:17px;text-align:left;vertical-align:-1px;line-height:1}\n#m .synopsis,#m .latest{font-size:15px;line-height:1.6}\n#m .exchange{border-left:2px solid var(--border,#ddd);padding-left:13px;margin:6px 0 12px}\n#m .older{border-top:1px solid var(--border,#ddd);margin-top:11px;padding-top:10px}\n#m .byline{color:var(--text-primary);margin-bottom:4px}\n#m .envelope{margin-top:7px}\n#m article textarea{display:block;line-height:1.45;padding:7px 12px;margin:7px 0 0;border:1px solid var(--border-strong,#ccc);border-radius:8px;min-height:calc(2lh + 16px);background:var(--surface-2,Canvas);color:var(--text-primary,CanvasText)}\n#m .decisions{gap:6px;align-items:center;margin-top:12px}\n#m .decisions .additions{display:flex;gap:5px;margin-left:auto}\n#m .additions button[aria-pressed=true]{background:var(--text-accent)!important;border-color:var(--text-accent)!important;color:var(--surface-2)!important}\n#m .selection{border:1px solid var(--border-strong,#ccc);border-radius:8px;padding:8px 11px;margin-top:10px;font-size:13px}\n#m .project{margin-top:10px}\n#m .project select{max-width:100%}\n#m .unsent:not(:empty){margin-top:6px;color:var(--text-warning,#986008)}\n#m .simple-foot{align-items:center;gap:6px 12px;border-top:1px solid var(--border,#ddd);padding-top:12px}\n#m .submit-board{font-size:14px;color:var(--text-primary);padding:7px 12px}\n#m .deep{\n  --ink:var(--text-primary);--rule:var(--border);--paper:var(--surface-2);\n  --soft:var(--text-secondary);--hover:var(--surface-1);\n  box-sizing:border-box;container-type:inline-size;background:var(--paper);border:1px solid var(--rule);\n  border-radius:15px;padding:19px 20px 17px;line-height:1.52\n}\n#m .deep .row{display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:6px 12px}\n#m .deep .title{font-size:17px;letter-spacing:-.02em;font-weight:600}\n#m .deep .s,#m .deep small{font-size:13px;color:var(--soft)}\n#m .deep article{padding:12px 0 14px;border:0;border-block:1px solid var(--rule);border-radius:0;margin:12px 0 15px}\n#m .deep .exchange{margin-bottom:1px}\n#m .deep .question{font-weight:600;margin-bottom:8px}\n#m .direction{display:flex;gap:10px;align-items:center;padding:9px 12px;border:1px solid var(--rule);border-radius:9px;cursor:pointer}\n#m .direction+.direction,#m .prepared+.direction{margin-top:7px}\n#m .deep .prepared{margin:0 0 14px}\n#m .deep .prepared .envelope{margin:8px 0 6px}\n#m .direction:hover,#m .deep button:hover:not(:disabled,.expand){background:var(--hover)}\n#m .direction input{margin:0;width:16px;height:16px;flex:none;accent-color:var(--ink);cursor:inherit}\n#m .direction b{font-weight:560}\n#m .direction small{display:block}\n#m .direction:has(:checked),#m .deep .b button[aria-pressed=true]{background:var(--hover);color:var(--ink);border-color:var(--ink)}\n#m .deep .wording{display:block;margin-top:10px}\n#m .deep .envelope{margin:9px 0 6px}\n#m .deep textarea{padding:10px 12px;line-height:1.48;font-size:15px;color:inherit;background:var(--paper);border:1px solid var(--border-strong,#ccc);border-radius:9px;margin:0;min-height:calc(3lh + 22px)}\n#m .deep .wording textarea{margin-top:5px}\n#m .deep .picked{flex:1 1 155px;font-size:15px;font-weight:580}\n#m .deep .writing{overflow-anchor:none}\n#m .deep .letter{font-size:15px;line-height:1.48}\n#m .deep button:not(.expand){font:inherit;font-size:14px;line-height:1.3;min-height:34px;color:var(--soft);border:0;border-radius:8px;background:var(--paper);padding:7px 6px;cursor:pointer}\n#m .deep .b{margin-bottom:8px}\n#m .deep .b button{font-size:13px;padding-inline:12px;white-space:normal;border:1px solid var(--rule)}\n#m .deep .foot{margin-top:14px;padding-top:13px;border-top:1px solid var(--rule)}\n#m .deep .foot .s:empty{display:none}\n#m .deep .foot .s:not(:empty){flex:1 1 155px}\n#m .deep .foot:has(.review.deep-primary) .s:not(:empty){flex-basis:0}\n#m .deep .foot .issue{color:var(--text-danger,light-dark(#9b3626,#ffb5a5))}\n#m .deep .foot .deep-primary{margin-left:auto;padding-inline:12px;background:var(--ink);border:1px solid var(--ink);color:var(--paper);font-weight:520}\n#m .deep .foot .review{order:-1;margin:0 auto 0 0}\n#m .deep .foot .review,#m .deep .foot .review:not([hidden])~.deep-primary{max-width:calc(50% - 6px);box-sizing:border-box}\n@container(max-width:280px){#m .deep .foot .review:not([hidden])~.deep-primary{padding-inline:6px}}\n#m .deep .foot .deep-primary:hover:not(:disabled){background:var(--ink);filter:brightness(.93)}\n#m .deep .foot .deep-primary:disabled{color:var(--soft);background:var(--hover);border-color:var(--rule);cursor:default;opacity:1}\n#m[data-inline] .decisions button{padding:6px 9px!important;font-size:13px!important;line-height:19px!important}\n@container(max-width:612px){#m .decisions button{padding-inline:8px}#m .decisions{gap:5px}}\n@container(max-width:554px){#m .decisions button{padding-inline:7px}#m .decisions .additions{margin-left:0}}";
    m.before(style);
    m.setAttribute('data-inline','');
    mountMailCards(m,data,null,()=>typeof sendPrompt==='function'?s=>sendPrompt(s):null);
    err.textContent='';
  }catch(e){
    m.replaceChildren();
    err.textContent='This card did not load: '+e.message+'. Nothing was changed.';
  }
}
