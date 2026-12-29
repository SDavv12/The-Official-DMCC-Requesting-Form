/* New actions travel on the existing "list" route; "task" says what to do. */
async function ask(body){
  const j=await rcall(Object.assign({},body,{action:"list",task:body.action}));
  if(j&&j.requests)throw new Error("Apps Script is still the old version. Update Features and deploy a New version.");
  return j;
}
/* "Item list" page for Main Stock: add new items without editing Excel. */
(function(){
let extra=[];
const host=document.querySelector(".w");
document.head.insertAdjacentHTML("beforeend",`<style>
#vm{color:#e2e8f0;max-width:960px;margin:0 auto;padding:20px 16px}
#vm h2{margin:12px 0 4px}#vm p{color:#94a3b8;margin:0 0 16px}
#vm form{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px;align-items:end;background:#111a2b;border:1px solid #243041;border-radius:12px;padding:16px}
#vm label{display:grid;gap:6px;font-size:14px}
#vm input,#vm select{width:100%;box-sizing:border-box;min-height:44px;padding:0 10px;background:#0b1220;color:#e2e8f0;border:1px solid #334155;border-radius:8px;font:inherit}
#vm button{min-height:44px;padding:0 16px;border-radius:8px;border:1px solid #334155;background:#111a2b;color:#e2e8f0;cursor:pointer}
#vm button.go{background:#2dd4bf;border-color:#2dd4bf;color:#042f2e;font-weight:700}
#vm .tw{overflow-x:auto}#vm table{width:100%;border-collapse:collapse;margin-top:12px}
#vm th,#vm td{text-align:left;padding:8px;border-bottom:1px solid #243041}
#mMsg{min-height:22px;margin:10px 0}
#vm form,#vm .tw{border-radius:16px}#vm .tw{background:#111a2b;border:1px solid #243041;padding:4px 10px;margin-top:12px}#vm table{margin:0}
#vm label[hidden]{display:none}
/* same entrance as Requests and Dashboard */
#vm.view-enter>*{animation:viewIn .48s cubic-bezier(.22,1,.36,1) both}
#vm.view-enter>:nth-child(2),#vm.view-enter>:nth-child(3){animation-delay:.08s}
#vm.view-enter>form{animation-delay:.13s}
#vm.view-enter>:nth-child(n+5){animation-delay:.2s}
@media(prefers-reduced-motion:reduce){#vm.view-enter>*{animation:none}}
</style>`);
host.insertAdjacentHTML("beforeend",`<div id="vm" hidden class="noprint">
<button type="button" id="mBack">Back to dashboard</button>
<h2>Item list</h2><p>Add a new medical item. Departments see it the next time they open or refresh the form.</p>
<form id="mForm">
<label>Item code<input id="mCode" required maxlength="30"></label>
<label>Item name<input id="mName" required maxlength="200"></label>
<label>Category<select id="mCat"></select></label>
<label id="mNewBox" hidden>New category name<input id="mNew" maxlength="40"></label>
<label>Default unit<select id="mUnit"></select></label>
<button class="go" id="mAdd">Add item</button>
</form>
<div id="mMsg" role="status"></div>
<input id="mFind" placeholder="Search added items" aria-label="Search added items">
<div class="tw"><table><thead><tr><th>Code</th><th>Name</th><th>Category</th><th>Unit</th><th>Added by</th><th></th></tr></thead><tbody id="mRows"></tbody></table></div>
</div>`);

const key=c=>String(c).replace(/^0+/,"").toLowerCase();
/* put added items into the same lists the Excel items use */
function merge(){
  if(!LOADED)return;
  extra.forEach(x=>{
    const d=DEPTS.find(d=>d.cat===x.cat);
    const arr=d?(DL[d.cat]=DL[d.cat]||[]):ITEMS;
    if(!arr.some(i=>key(i[0])===key(x.code)))arr.push([x.code,x.name,x.cat,x.unit]);
    if(!d&&!CATS.includes(x.cat))CATS.push(x.cat);
  });
}
const oList=list,oChips=drawChips,oView=setView,oApp=showApp;
list=function(){merge();oList()};
drawChips=function(){merge();oChips()};
setView=function(v){
  const entering=v==="m"&&$("vm").hidden;
  oView(v);
  document.querySelectorAll(".dash-side .dash-nav a").forEach(a=>{if(a.dataset.items)a.classList.toggle("on",v==="m");else if(v==="m")a.classList.remove("on")});
  $("vm").hidden=v!=="m";
  if(v==="m"){document.body.classList.add("dash-on");draw_();if(entering)playViewAnim("vm");refresh()}
};
showApp=function(){$("vm").hidden=true;oApp();refresh()};

function options(){
  const keep=$("mCat").value;
  const cats=[...new Set((CFG.CATEGORY_ORDER||[]).concat(DEPTS.map(d=>d.cat),CATS.slice(1)))];
  $("mCat").innerHTML=cats.map(c=>`<option>${esc(c)}</option>`).join("")+`<option value="__new">+ Add new category…</option>`;
  if(keep)$("mCat").value=keep;
  if(!$("mUnit").options.length)$("mUnit").innerHTML=UNITS.map(u=>`<option>${esc(u)}</option>`).join("");
}
function newBox(){const on=$("mCat").value==="__new";$("mNewBox").hidden=!on;$("mNew").required=on}
/* typed name, reusing the existing spelling if the category is already there */
function chosenCat(){
  if($("mCat").value!=="__new")return $("mCat").value;
  const n=$("mNew").value.replace(/\s+/g," ").trim();
  if(!n||/^(all|__new)$/i.test(n))return "";
  const same=[...$("mCat").options].find(o=>o.value.toLowerCase()===n.toLowerCase());
  return same?same.value:n;
}
function draw_(){
  options();
  const q=$("mFind").value.trim().toLowerCase();
  $("mRows").innerHTML=extra.filter(x=>(x.code+" "+x.name).toLowerCase().includes(q)).reverse().map(x=>
    `<tr><td>${esc(x.code)}</td><td>${esc(x.name)}</td><td>${esc(x.cat)}</td><td>${esc(x.unit)}</td><td>${esc(x.by)}</td><td><button type="button" data-rm="${esc(x.code)}">Remove</button></td></tr>`
  ).join("")||`<tr><td colspan="6">No added items to show.</td></tr>`;
}
function apply(j){extra=j.items||[];drawChips();list();draw_()}
async function refresh(){
  if(!SESS)return;
  try{const j=await ask({action:"items"});if(j)apply(j)}
  catch(e){console.error(e);$("mMsg").textContent="Couldn’t load added items. "+String(e.message).replace("SERVER:","")}
}
$("mForm").onsubmit=async e=>{
  e.preventDefault();
  let code=$("mCode").value.trim();if(/^\d+$/.test(code))code=code.padStart(4,"0");
  const name=$("mName").value.trim();
  if(!code||!name)return $("mMsg").textContent="Fill in the item code and name.";
  const dup=ITEMS.concat(...Object.values(DL)).find(i=>key(i[0])===key(code));
  if(dup)return $("mMsg").textContent=`Code ${code} is already used by ${dup[1]}.`;
  const cat=chosenCat();
  if(!cat)return $("mMsg").textContent="Type a name for the new category.";
  $("mAdd").disabled=true;$("mMsg").textContent="Saving…";
  try{
    const j=await ask({action:"addItem",code,name,cat,unit:$("mUnit").value});
    if(j){apply(j);$("mCat").value=cat;$("mNew").value="";newBox();$("mCode").value=$("mName").value="";$("mMsg").textContent=`Added ${name}.`;$("mCode").focus()}
  }catch(err){$("mMsg").textContent=String(err.message).replace("SERVER:","")}
  $("mAdd").disabled=false;
};
$("mRows").onclick=async e=>{
  const b=e.target.closest("[data-rm]");if(!b)return;
  if(b.textContent!=="Confirm remove")return b.textContent="Confirm remove";
  b.disabled=true;
  try{
    const j=await ask({action:"removeItem",code:b.dataset.rm});
    if(!j)return;
    const gone=a=>a.filter(i=>key(i[0])!==key(b.dataset.rm));
    ITEMS=gone(ITEMS);Object.keys(DL).forEach(k=>DL[k]=gone(DL[k]));
    apply(j);$("mMsg").textContent="Item removed.";
  }catch(err){$("mMsg").textContent=String(err.message).replace("SERVER:","");b.disabled=false}
};
$("mCat").onchange=()=>{newBox();if($("mCat").value==="__new")$("mNew").focus()};
$("mFind").oninput=draw_;
$("mBack").onclick=()=>setView("d");

/* menu link in both sidebars, only for stock/admin (the sidebars only show for them) */
document.querySelectorAll(".dash-side .dash-nav").forEach(n=>{
  const a=document.createElement("a");a.href="#";a.textContent="Item list";a.dataset.items="1";
  a.onclick=e=>{e.preventDefault();if(isSt())setView("m")};
  n.appendChild(a);
});
refresh();
})();

/* After-hours requests: Main Stock opens the form for departments outside 6 AM - 4 PM */
(function(){
const sec=$("dsec-overview");
document.head.insertAdjacentHTML("beforeend",`<style>
#hb{display:flex;align-items:stretch;margin:0 0 16px;padding:18px 20px;border:1px solid #2a3852;border-radius:18px;background:linear-gradient(#121d31,#0c1526);color:#fff;box-shadow:0 10px 28px rgba(0,0,0,.3)}
#hb .s{display:flex;align-items:center;gap:16px;padding:0 28px}
#hb .s+.s{border-left:1px solid #3a4763}
#hb .a{flex:1;padding-left:0}#hb .z{padding-right:0;position:relative}
#hb .ic{width:56px;height:56px;flex:none;border-radius:50%;background:#1d2940;display:grid;place-items:center}
#hb svg{width:26px;height:26px;fill:none;stroke:#cbd5e1;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
#hb .tx{flex:1;text-align:left}#hb .a .tx{border-left:1px solid #3a4763;padding-left:24px}
#hb small{display:block;color:#a9b6cc;font-size:13px}
#hb b{display:block;font-size:16px}#hb #hbTime{font-size:38px;line-height:1.1;font-variant-numeric:tabular-nums}
#hb button{font:inherit;cursor:pointer;color:#fff}
#hb #hbSw{width:62px;height:32px;flex:none;padding:0;border:0;border-radius:99px;background:#3a4763;position:relative}
#hbSw::after{content:"";position:absolute;top:3px;left:3px;width:26px;height:26px;border-radius:50%;background:#fff;transition:left .15s}
#hb #hbSw[aria-checked="true"]{background:#e5bd66}#hbSw[aria-checked="true"]::after{left:33px}
#hb #hbSw[data-lock]{cursor:default}
#hb #hbMore{display:flex;align-items:center;gap:14px;min-height:54px;padding:0 20px;border:1px solid #2f3d59;border-radius:16px;background:#172238;font-weight:600}
#hbMenu{position:absolute;right:0;top:calc(100% - 4px);z-index:40;min-width:220px;padding:6px;border:1px solid #2f3d59;border-radius:12px;background:#172238}
#hbMenu button{display:block;width:100%;min-height:42px;padding:0 12px;border:0;border-radius:8px;background:none;text-align:left}
#hbMenu button:hover{background:#243352}
@media(max-width:860px){#hb{flex-direction:column;gap:14px}#hb .s{padding:0}#hb .s+.s{border:0;border-top:1px solid #3a4763;padding-top:14px}#hbMenu{left:0;top:100%}}
</style>`);
sec.insertAdjacentHTML("beforebegin",`<div id="hb" class="noprint">
<div class="s a"><span class="ic"><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M12 7v5h4"/></svg></span><div class="tx"><small id="hbText">Departments can request until</small><b id="hbTime">16:00</b></div></div>
<div class="s"><button type="button" id="hbSw" role="switch" aria-checked="false" aria-labelledby="hbState"></button><div style="min-width:200px"><b id="hbState"></b><small id="hbSub" role="status"></small></div></div>
<div class="s z"><button type="button" id="hbMore" aria-expanded="false" aria-controls="hbMenu"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 6h16v14H4zM4 10h16M8 3v5M16 3v5"/></svg>Custom<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M9 6l6 6-6 6"/></svg></button>
<div id="hbMenu" hidden><button type="button" data-h="1">Allow 1 hour</button><button type="button" data-h="2">Allow 2 hours</button><button type="button" data-h="midnight">Allow until midnight</button><button type="button" data-h="off">Back to normal hours</button></div></div></div>`);
/* normal hours = what isPortalOpen() says when there is no extra time */
function normalNow(){const u=OPEN_UNTIL;OPEN_UNTIL=0;const r=isPortalOpen();OPEN_UNTIL=u;return r}
function show(){
  const extra=OPEN_UNTIL>Date.now(),normal=normalNow(),on=extra||normal;
  const hm=extra?new Date(OPEN_UNTIL).toLocaleTimeString("en-GB",{timeZone:CFG.TIMEZONE||"Asia/Phnom_Penh",hour:"2-digit",minute:"2-digit"}):"";
  /* during the day an extension that ends before 16:00 changes nothing */
  const late=extra&&(!normal||hm>"16:00"||hm<"06:00");
  $("hbText").textContent=on?"Departments can request until":"Departments can request again at";
  $("hbTime").textContent=late?hm:on?"16:00":"06:00";
  $("hbSw").setAttribute("aria-checked",on);
  $("hbSw").toggleAttribute("data-lock",normal&&!extra);
  $("hbState").textContent=on?"Request Enabled":"Request Disabled";
  $("hbSub").textContent=extra?"Turn off to end the extra time":normal?"Normal hours, 6:00 AM – 4:00 PM":"Turn on to allow 1 hour";
}
async function setHours(mode){
  $("hbSw").disabled=true;
  try{const j=await ask({action:"setHours",mode});if(j)keep(j.until||0)}
  catch(err){console.error(err);$("hbSub").textContent="Couldn’t change the hours. Google replied: "+String(err.message).replace("SERVER:","")}
  $("hbSw").disabled=false;
}
const menu=open=>{$("hbMenu").hidden=!open;$("hbMore").setAttribute("aria-expanded",open)};
$("hbSw").onclick=()=>{if(OPEN_UNTIL>Date.now())setHours("off");else if(!normalNow())setHours("1")};
$("hbMore").onclick=()=>menu($("hbMenu").hidden);
$("hbMenu").onclick=e=>{const m=e.target.dataset.h;if(m){menu(false);setHours(m)}};
document.addEventListener("click",e=>{if(!e.target.closest("#hb .z"))menu(false)});
document.addEventListener("keydown",e=>{if(e.key==="Escape")menu(false)});
function keep(u){OPEN_UNTIL=u;if(SESS){SESS.until=u;setSess(SESS)}show()}
async function check(){
  if(!SESS)return;
  try{
    const j=await ask({action:"hours"});if(!j)return;
    const hadExtra=OPEN_UNTIL>0;keep(j.until||0);
    if(hadExtra&&!isPortalOpen())enforceHours(SESS.role);   // extra time ended
  }catch(e){console.error(e)}
}
const oApp=showApp;showApp=function(){oApp();check()};
show();check();setInterval(check,60000);
})();
