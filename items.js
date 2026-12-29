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
</style>`);
host.insertAdjacentHTML("beforeend",`<div id="vm" hidden class="noprint">
<button type="button" id="mBack">Back to dashboard</button>
<h2>Item list</h2><p>Add a new medical item. Departments see it the next time they open or refresh the form.</p>
<form id="mForm">
<label>Item code<input id="mCode" required maxlength="30"></label>
<label>Item name<input id="mName" required maxlength="200"></label>
<label>Category<select id="mCat"></select></label>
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
  oView(v);
  $("vm").hidden=v!=="m";
  if(v==="m"){document.body.classList.add("dash-on");draw_();refresh()}
};
showApp=function(){$("vm").hidden=true;oApp();refresh()};

function options(){
  const keep=$("mCat").value;
  const cats=[...new Set((CFG.CATEGORY_ORDER||[]).concat(DEPTS.map(d=>d.cat),CATS.slice(1)))];
  $("mCat").innerHTML=cats.map(c=>`<option>${esc(c)}</option>`).join("");
  if(keep)$("mCat").value=keep;
  if(!$("mUnit").options.length)$("mUnit").innerHTML=UNITS.map(u=>`<option>${esc(u)}</option>`).join("");
}
function draw_(){
  options();
  const q=$("mFind").value.trim().toLowerCase();
  $("mRows").innerHTML=extra.filter(x=>(x.code+" "+x.name).toLowerCase().includes(q)).reverse().map(x=>
    `<tr><td>${esc(x.code)}</td><td>${esc(x.name)}</td><td>${esc(x.cat)}</td><td>${esc(x.unit)}</td><td>${esc(x.by)}</td><td><button type="button" data-rm="${esc(x.code)}">Remove</button></td></tr>`
  ).join("")||`<tr><td colspan="6">No added items to show.</td></tr>`;
}
function apply(j){extra=j.items||[];draw_();drawChips();list()}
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
  $("mAdd").disabled=true;$("mMsg").textContent="Saving…";
  try{
    const j=await ask({action:"addItem",code,name,cat:$("mCat").value,unit:$("mUnit").value});
    if(j){apply(j);$("mCode").value=$("mName").value="";$("mMsg").textContent=`Added ${name}.`;$("mCode").focus()}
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
$("mFind").oninput=draw_;
$("mBack").onclick=()=>setView("d");

/* menu link in both sidebars, only for stock/admin (the sidebars only show for them) */
document.querySelectorAll(".dash-side .dash-nav").forEach(n=>{
  const a=document.createElement("a");a.href="#";a.textContent="Item list";
  a.onclick=e=>{e.preventDefault();if(isSt())setView("m")};
  n.appendChild(a);
});
refresh();
})();

/* After-hours requests: Main Stock opens the form for departments outside 6 AM - 4 PM */
(function(){
const sec=$("dsec-overview");
sec.insertAdjacentHTML("beforebegin",`<div id="hb" class="noprint" style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:0 0 16px;padding:14px;border:1px solid #334155;border-radius:12px;background:#111a2b;color:#e2e8f0">
<strong id="hbText" role="status" style="flex:1 1 240px">After-hours requests</strong>
<button type="button" data-h="1">Allow 1 hour</button>
<button type="button" data-h="2">Allow 2 hours</button>
<button type="button" data-h="midnight">Allow until midnight</button>
<button type="button" data-h="off">Back to normal hours</button></div>`);
$("hb").querySelectorAll("button").forEach(b=>b.style.cssText="min-height:44px;padding:0 14px;border-radius:8px;border:1px solid #334155;background:#0b1220;color:#e2e8f0;cursor:pointer");
function show(){
  $("hbText").textContent=OPEN_UNTIL>Date.now()
    ?"Departments can request until "+new Date(OPEN_UNTIL).toLocaleTimeString("en-GB",{timeZone:CFG.TIMEZONE||"Asia/Phnom_Penh",hour:"2-digit",minute:"2-digit"})
    :"Departments can request 6:00 AM – 4:00 PM";
}
function keep(u){OPEN_UNTIL=u;if(SESS){SESS.until=u;setSess(SESS)}show()}
async function check(){
  if(!SESS)return;
  try{
    const j=await ask({action:"hours"});if(!j)return;
    const hadExtra=OPEN_UNTIL>0;keep(j.until||0);
    if(hadExtra&&!isPortalOpen())enforceHours(SESS.role);   // extra time ended
  }catch(e){console.error(e)}
}
$("hb").onclick=async e=>{
  const mode=e.target.dataset.h;if(!mode)return;
  e.target.disabled=true;
  try{const j=await ask({action:"setHours",mode});if(j)keep(j.until||0)}
  catch(err){console.error(err);$("hbText").textContent="Couldn’t change the hours. Google replied: "+String(err.message).replace("SERVER:","")}
  e.target.disabled=false;
};
const oApp=showApp;showApp=function(){oApp();check()};
show();check();setInterval(check,60000);
})();
