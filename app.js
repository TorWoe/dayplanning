"use strict";
const $ = id => document.getElementById(id);
const categories = ["Eigene Themen","Familie und Zuhause","Gemeinsame Zeit"];
const icons = ['<rect x="4" y="4" width="16" height="12" rx="1"/><path d="M2 19h20"/>','<path d="m2 11 10-8 10 8M5 9v12h5v-7h4v7h5V9"/>','<circle cx="9" cy="8" r="3"/><path d="M2 20v-2a7 7 0 0 1 14 0v2M16 5a3 3 0 0 1 0 6m2 3a5 5 0 0 1 4 5"/>'];
function el(tag,txt,cls){const n=document.createElement(tag);if(txt!==undefined)n.textContent=txt;if(cls)n.className=cls;return n;}
function button(txt,click){const b=el("button",txt);b.type="button";b.onclick=click;return b;}
const pad=n=>String(n).padStart(2,"0");
const dateKey=d=>[d.getFullYear(),pad(d.getMonth()+1),pad(d.getDate())].join("-");
const localDate=s=>new Date(s+"T12:00:00");
function shift(s,n){const d=localDate(s);d.setDate(d.getDate()+n);return dateKey(d);}
const time=n=>pad(Math.floor(n/60)%24)+":"+pad(n%60);
const minutes=s=>Number(s.slice(0,2))*60+Number(s.slice(3));
const end=e=>minutes(e.until)||1440;
let day=dateKey(new Date()), entries=[], draft, original, saving=false, loading, connected=false;
function message(error){return error?.errorCode?.includes("interaction") ? "Bitte mit Microsoft erneut anmelden." : error.message || "Verbindung unterbrochen.";}
function accountUI(){
  $("accountName").textContent=Cloud.person() || Cloud.user?.displayName || "OneDrive verbinden";
  $("info").textContent=Cloud.user ? "Angemeldet als "+Cloud.user.displayName+(Cloud.folder?" · MuT/dayplanning":" · Bitte wähle den bereits freigegebenen Ordner.") : "Melde dich mit deinem persönlichen Microsoft-Konto an, um beide Tagespläne zu sehen und deinen Kalender zu bearbeiten.";
  $("folderStep").hidden=!Cloud.user || (Cloud.folder && connected);
  $("roleStep").hidden=!Cloud.folder || !connected || !!Cloud.person();
  $("login").hidden=!!Cloud.user && connected;
  $("logout").hidden=!Cloud.account;
  $("refresh").hidden=!Cloud.folder;
  $("roles").replaceChildren(...Cloud.people.map(p=>{const b=button(p,()=>connectionAction(async()=>{await Cloud.bind(p);await refresh();$("connection").close();}));b.disabled=!!Cloud.profiles[p];return b;}));
}
async function connectionAction(fn){
  $("connectionError").textContent="";
  try{await fn();}catch(e){$("connectionError").textContent=message(e);}finally{accountUI();}
}
function connect(){accountUI();if(!$("connection").open)$("connection").showModal();}
$("account").onclick=connect;
$("login").onclick=()=>connectionAction(()=>Cloud.login()); $("logout").onclick=()=>connectionAction(()=>Cloud.logout());
$("closeConnect").onclick=()=>$("connection").close();
$("openFolder").onclick=()=>connectionAction(async()=>{await Cloud.shared($("share").value.trim());await refresh();});
async function refresh(){
  if(!Cloud.folder)return;
  if(loading)return loading;
  loading=(async()=>{
    try{entries=await Cloud.list();connected=true;$("status").textContent="OneDrive · Aktualisiert um "+new Date().toLocaleTimeString("de-DE",{hour:"2-digit",minute:"2-digit"});render();}
    catch(e){connected=false;$("status").textContent="Synchronisierung fehlgeschlagen · "+message(e);throw e;}
    finally{loading=null;accountUI();}
  })();return loading;
}
function backgroundRefresh(){if(!saving && !document.hidden)refresh().catch(()=>{});}
$("refresh").onclick=backgroundRefresh;
document.addEventListener("visibilitychange",backgroundRefresh);
window.addEventListener("online",backgroundRefresh);
setInterval(backgroundRefresh,60000);
function palette(p){
  const box=$("palette"+p[0]);box.replaceChildren(el("h2",p+"s Elemente"));
  categories.forEach((category,i)=>{
    const b=button("",()=>{if(!Cloud.person() || !connected){connect();return;}openEntry(p,i);});
    b.className="cat"+i; b.disabled=!!Cloud.person() && Cloud.person()!==p;
    b.setAttribute("aria-label",category+" für "+p+" planen");
    const icon=el("span",undefined,"symbol");icon.innerHTML='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round" stroke-linecap="round" aria-hidden="true">'+icons[i]+'</svg>';
    const label=el("span");label.append(el("strong",category),el("small",p));b.append(icon,label,el("em","+"));box.append(b);
  });
}
// Assign simultaneous appointments separate columns within each connected group.
function layout(items){
  const result=[];let group=[],ends=[],groupEnd=-1;
  function finish(){for(const item of group)result.push({...item,columns:ends.length});group=[];ends=[];}
  for(const item of [...items].sort((a,b)=>minutes(a.from)-minutes(b.from)||end(b)-end(a))){
    const start=minutes(item.from);
    if(start>=groupEnd){finish();groupEnd=-1;}
    let column=ends.findIndex(n=>n<=start);if(column<0)column=ends.length;
    ends[column]=end(item);groupEnd=Math.max(groupEnd,end(item));group.push({item,column});
  }
  finish();return result;
}
function lane(p){
  const items=entries.filter(e=>e.date===day&&e.person===p),box=$("lane"+p[0]);box.replaceChildren();
  const count=$("count"+p[0]);count.replaceChildren();
  if(connected){
    const show=button(String(items.length),()=>{
      $("agendaTitle").textContent=p+" · "+localDate(day).toLocaleDateString("de-DE");
      $("agendaItems").replaceChildren(...[...items].sort((a,b)=>a.from.localeCompare(b.from)).map(item=>button(item.from+"–"+item.until+" · "+categories[item.category],()=>{$("agenda").close();openEntry(p,item.category,item);})));
      if(!items.length)$("agendaItems").textContent="Für diesen Tag sind keine Einträge geplant.";
      $("agenda").showModal();
    });show.title="Alle Einträge von "+p+" anzeigen";show.setAttribute("aria-label",show.title);count.append(show);
  }
  for(const {item,column,columns} of layout(items)){
    const b=button("",()=>openEntry(p,item.category,item));b.className="event cat"+item.category;b.dataset.entryId=item.id;
    const start=minutes(item.from);Object.assign(b.style,{top:start/14.4+"%",height:(end(item)-start)/14.4+"%",left:(100*column/columns)+"%",width:(100/columns)+"%"});
    const interval=item.from+"–"+item.until;
    b.title=[categories[item.category],p,interval,...(item.tags||[]),item.note].filter(Boolean).join(" · ");
    b.setAttribute("aria-label",b.title);
    b.append(el("small",interval),el("b",categories[item.category]),el("span",p));
    if(item.tags?.length)b.append(el("span",item.tags.map(t=>"#"+t).join(" ")));
    if(item.note)b.append(el("span",item.note));box.append(b);
  }
}
function renderNow(){const now=new Date();$("now").hidden=day!==dateKey(now);$("now").style.top=(now.getHours()*60+now.getMinutes())/14.4+"%";}
function render(){
  const d=localDate(day);$("date").value=day;$("title").textContent=d.toLocaleDateString("de-DE",{weekday:"long",day:"numeric",month:"long",year:"numeric"});
  const monday=shift(day,-((d.getDay()+6)%7));$("week").replaceChildren();
  for(let i=0;i<7;i++){const key=shift(monday,i),wd=localDate(key);const b=button("",()=>setDay(key));b.append(el("small",wd.toLocaleDateString("de-DE",{weekday:"short"})),el("b",pad(wd.getDate())));b.setAttribute("aria-label",wd.toLocaleDateString("de-DE",{dateStyle:"full"}));if(key===day)b.setAttribute("aria-current","date");$("week").append(b);}
  for(const p of Cloud.people){palette(p);lane(p);}renderNow();if($("journal").open)renderJournal();
}
function setDay(key){if(key){day=key;render();}}
$("prev").onclick=()=>setDay(shift(day,-1));$("next").onclick=()=>setDay(shift(day,1));$("today").onclick=()=>setDay(dateKey(new Date()));$("date").onchange=e=>setDay(e.target.value);
$("date").onclick=e=>{try{e.target.showPicker();}catch{}};
for(let h=0;h<24;h++)$("hours").append(el("div",time(h*60),"hour"));
function openEntry(person,category,item){
  original=item;const start=Math.min(1380,Math.round(($("scroll").scrollTop/72)*4)*15);
  draft=item || {id:crypto.randomUUID(),date:day,person,category,from:time(start),until:time(start+60),tags:[],note:""};
  $("entryOwner").textContent=person+" · "+(item?"Eintrag":"Neuer Eintrag");$("entryTitle").textContent=categories[category];
  const readonly=!connected || person!==Cloud.person();
  for(const [id,value] of Object.entries({entryDate:draft.date,from:draft.from,until:draft.until,tags:(draft.tags||[]).join(", "),note:draft.note||""})){
    $(id).value=value;$(id).readOnly=readonly;
  }
  $("ical").hidden=!item;$("save").hidden=readonly;$("remove").hidden=readonly || !item;$("entryError").textContent="";$("editor").showModal();
}
async function writeEntry(remove){
  if(saving)return;
  const value={id:draft.id,person:draft.person,category:draft.category,date:$("entryDate").value,from:$("from").value,until:$("until").value,tags:[...new Set($("tags").value.split(",").map(t=>t.trim()).filter(Boolean))],note:$("note").value};
  if(!remove && (value.from===value.until || end(value)<=minutes(value.from))){$("entryError").textContent="Das Ende muss nach dem Beginn liegen. 00:00 als Ende steht für Mitternacht.";return;}
  if(remove && !confirm("Diesen Eintrag aus deinem Tagesplan löschen?"))return;
  saving=true;for(const id of ["save","remove","cancel"])$(id).disabled=true;
  try{if(loading)await loading;await Cloud.change(value,original,remove);$("editor").close();if(!remove)setDay(value.date);await refresh();if(!remove)$("scroll").scrollTop=Math.max(0,minutes(value.from)*72/60-24);}
  catch(e){const msg=message(e);$("entryError").textContent=msg;if(!$("editor").open)$("status").textContent=msg;if([404,409,412].includes(e.status))await refresh().catch(()=>{});}
  finally{saving=false;for(const id of ["save","remove","cancel"])$(id).disabled=false;}
}
$("editor").oncancel=e=>{if(saving)e.preventDefault();};$("cancel").onclick=()=>$("editor").close();$("remove").onclick=()=>writeEntry(true);$("form").onsubmit=e=>{e.preventDefault();writeEntry(false);};
$("closeAgenda").onclick=()=>$("agenda").close();
render();$("scroll").scrollTop=7*72;setInterval(renderNow,30000);
(async()=>{try{await Cloud.init();if(Cloud.folder)await refresh();if(Cloud.user&&!Cloud.person())connect();}catch(e){$("status").textContent=message(e);$("connectionError").textContent=message(e);}finally{accountUI();}})();

let journalDate = new Date();
journalDate.setDate(1);
const monthFormat = new Intl.DateTimeFormat("de-DE", {month:"long"});
for (let month = 0; month < 12; month++) {
  $("journalMonth").add(new Option(monthFormat.format(new Date(2020,month,1)), String(month)));
}
const filters = categories.map((name,index) => {
  const label = el("label", undefined, "cat"+index);
  const input = el("input");
  input.type = "checkbox";
  input.checked = true;
  input.onchange = renderJournal;
  label.append(input, document.createTextNode(name));
  $("journalFilters").append(label);
  return input;
});
function jumpToEntry(item) {
  $("journal").close();
  setDay(item.date);
  const target = Array.from($("lane"+item.person[0]).children).find(node => node.dataset.entryId === item.id);
  if (target) {
    target.scrollIntoView({block:"center",inline:"nearest"});
    target.focus({preventScroll:true});
  }
}
function renderJournal() {
  const year = journalDate.getFullYear();
  const years = new Set([year,...entries.map(item => Number(item.date.slice(0,4)))]);
  for(let offset=-10; offset<=10; offset++) years.add(year+offset);
  $("journalYear").replaceChildren(...Array.from(years).sort((a,b)=>a-b).map(y=>new Option(String(y),String(y))));
  $("journalYear").value = year;
  $("journalMonth").value = journalDate.getMonth();
  const selected = filters.filter(input=>input.checked).length;
  filters.forEach(input=>{input.disabled = selected === 1 && input.checked;});
  const prefix = dateKey(journalDate).slice(0,7);
  const items = entries.filter(item=>item.date.slice(0,7)===prefix && filters[item.category].checked)
    .sort((a,b)=>a.date.localeCompare(b.date)||a.from.localeCompare(b.from)||a.person.localeCompare(b.person));
  const rows = $("journalRows");
  rows.replaceChildren();
  if (!items.length) rows.append(el("p",connected ? "Für diese Auswahl sind keine Termine geplant." : "Bitte mit OneDrive verbinden, um die Termine zu laden."));
  let previousDate;
  for (const item of items) {
    if (item.date !== previousDate) {
      rows.append(el("h3",localDate(item.date).toLocaleDateString("de-DE",{weekday:"long",day:"numeric",month:"long"})));
      previousDate = item.date;
    }
    const duration = end(item)-minutes(item.from);
    const row = button("",()=>jumpToEntry(item));
    row.className = "journalRow cat"+item.category;
    row.title = "Im Tagesplan anzeigen";
    row.append(el("strong",item.from+"–"+item.until),el("small",duration+" Min."),el("span",item.person),el("b",categories[item.category]));
    rows.append(row);
  }
}
$("openJournal").onclick = ()=>{renderJournal();$("journal").showModal();};
$("closeJournal").onclick = ()=>$("journal").close();
function moveMonth(offset) {
  journalDate.setMonth(journalDate.getMonth()+offset);
  renderJournal();
}
$("previousMonth").onclick = ()=>moveMonth(-1);
$("nextMonth").onclick = ()=>moveMonth(1);
$("journalMonth").onchange = e=>{journalDate.setMonth(Number(e.target.value));renderJournal();};
$("journalYear").onchange = e=>{journalDate.setFullYear(Number(e.target.value));renderJournal();};

function calendarText(value) {
  return String(value).replace(/\\/g,"\\\\").replace(/\r\n|\r|\n/g,"\\n").replace(/[,;]/g,char=>"\\"+char);
}

// iCalendar counts UTF-8 bytes, including the space on continuation lines.
function foldCalendarLine(line) {
  const encoder = new TextEncoder();
  let folded = "", length = 0;
  for (const char of line) {
    const bytes = encoder.encode(char).length;
    if (length + bytes > 75) {
      folded += "\r\n ";
      length = 1;
    }
    folded += char;
    length += bytes;
  }
  return folded;
}
function calendarFile(item) {
  const stamp = new Date().toISOString().replace(/[-:]/g,"").replace(/\.\d{3}Z$/,"Z");
  const wallTime = (date,time) => date.replace(/-/g,"")+"T"+time.replace(":","")+"00";
  const endDate = item.until === "00:00" ? shift(item.date,1) : item.date;
  const lines = ["BEGIN:VCALENDAR","VERSION:2.0","PRODID:-//dayplanning//Tagesplan//DE","BEGIN:VEVENT",
    "UID:"+item.id+"@dayplanning.torwoe.github.io","DTSTAMP:"+stamp,
    "DTSTART:"+wallTime(item.date,item.from),"DTEND:"+wallTime(endDate,item.until),
    "SUMMARY:"+calendarText(categories[item.category]+" – "+item.person)];
  if (item.note) lines.push("DESCRIPTION:"+calendarText(item.note));
  if (item.tags?.length) lines.push("CATEGORIES:"+item.tags.map(calendarText).join(","));
  return [...lines,"END:VEVENT","END:VCALENDAR"].map(foldCalendarLine).join("\r\n")+"\r\n";
}
$("ical").onclick = () => {
  if (!original) return;
  const blob = new Blob([calendarFile(original)],{type:"text/calendar;charset=utf-8"});
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = original.date+"_"+original.from.replace(":","-")+"_"+original.person+"_"+categories[original.category]+".ics";
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(()=>URL.revokeObjectURL(link.href),30000);
};

$("showGraphic").onclick = () => $("planGraphic").showModal();
$("planGraphic").onclick = () => $("planGraphic").close();
