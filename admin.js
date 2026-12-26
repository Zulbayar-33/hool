let adminRows=[];
let adminPassword=sessionStorage.getItem("akumaAdmin")||"";
const $=id=>document.getElementById(id);
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));

async function load(){
  $("refreshBtn").disabled=true;
  $("tableBox").innerHTML='<div class="notice info">Уншиж байна...</div>';
  try{
    const r=await Api.call("adminDashboard",{password:adminPassword,periodOffset:Number($("adminPeriod").value||0)});
    if(!r.success)throw new Error(r.message);
    $("adminLogin").classList.add("hidden");$("dashboard").classList.remove("hidden");
    adminRows=r.rows||[];populateEmployees(r.employees||[]);
    $("fitStat").textContent=r.stats.fit;
    $("serviceStat").textContent=Number(r.stats.service||0).toLocaleString()+"₮";
    $("hoolStat").textContent=r.stats.hool;
    $("breakfastStat").textContent=r.stats.breakfast;
    $("totalFoodStat").textContent=r.stats.totalFood;
    $("totalMoneyStat").textContent=Number(r.stats.totalMoney||0).toLocaleString()+"₮";
    $("pendingStat").textContent=r.stats.pending;
    $("periodLabel").textContent="Тооцооны хугацаа: "+r.stats.period;
    render();loadApprovals();loadEmployees();
    $("logs").innerHTML=(r.logs||[]).map(x=>`<div class="log"><strong>${esc(x.action)}</strong><p>${esc(x.user)} • ${esc(x.detail)}</p><small class="muted">${esc(x.time)}</small></div>`).join("")||'<p class="muted">Лог байхгүй</p>';
  }catch(e){
    sessionStorage.removeItem("akumaAdmin");$("dashboard").classList.add("hidden");$("adminLogin").classList.remove("hidden");$("loginMsg").innerHTML=`<div class="notice error">${esc(e.message)}</div>`;
  }finally{$("refreshBtn").disabled=false;}
}

// ---------- Хуудаслалт: урт хүснэгтийг 25/50/100 мөрөөр хуваана ----------
const pager={entries:{page:1,size:25},approvals:{page:1,size:25},employees:{page:1,size:25}};
function pageRows(key,rows){const p=pager[key],pages=Math.max(1,Math.ceil(rows.length/p.size));if(p.page>pages)p.page=pages;return rows.slice((p.page-1)*p.size,p.page*p.size);}
function pagerHtml(key,total){const p=pager[key],pages=Math.max(1,Math.ceil(total/p.size)),from=total?(p.page-1)*p.size+1:0,to=Math.min(total,p.page*p.size);return `<div class="pager"><span class="muted">${from}–${to} / нийт ${total}</span><select class="input pager-size" onchange="setPageSize('${key}',this.value)">${[25,50,100].map(n=>`<option value="${n}"${n===p.size?" selected":""}>${n} мөр</option>`).join("")}</select><button class="btn btn-soft" ${p.page<=1?"disabled":""} onclick="goPage('${key}',-1)">‹ Өмнөх</button><span class="pager-num">${p.page} / ${pages}</span><button class="btn btn-soft" ${p.page>=pages?"disabled":""} onclick="goPage('${key}',1)">Дараах ›</button></div>`;}
function rerender(key){(key==="approvals"?renderApprovals:key==="employees"?renderEmployees:render)();}
function goPage(key,d){pager[key].page+=d;rerender(key);}
function setPageSize(key,v){pager[key].size=Number(v)||25;pager[key].page=1;rerender(key);}

function populateEmployees(items){const el=$("manualEmployee"),selected=el.value;el.innerHTML=`<option value="">Ажилтан сонгох</option>`+items.map(x=>`<option value="${esc(x.no)}">${esc(x.label)}</option>`).join("");el.value=selected;}
function render(){const f=$("sheetFilter").value,q=$("search").value.trim().toLowerCase();const rows=adminRows.filter(x=>(f==="all"||x.sheet===f)&&(!q||`${x.no} ${x.ovog} ${x.ner} ${x.job}`.toLowerCase().includes(q)));$("tableBox").innerHTML=bulkBar(rows)+`<table><thead><tr><th>Төрөл</th><th>№</th><th>Нэр</th><th>Албан тушаал</th><th>Огноо</th><th>Утга</th><th>Үйлдэл</th></tr></thead><tbody>${pageRows("entries",rows).map(x=>`<tr><td>${x.pending?pickBox(x):""}<span class="badge blue">${esc(x.sheet)}</span></td><td>${esc(x.no)}</td><td>${esc(x.ovog)} ${esc(x.ner)}</td><td>${esc(x.job)}</td><td>${esc(x.date)}</td><td><b>${esc(x.value)}</b></td><td>${x.pending?`<button class="btn btn-primary" onclick="pendingAction('${esc(x.sheet)}',${x.row},${x.col},'approve')">Зөвшөөрөх</button> <button class="btn btn-soft" onclick="pendingAction('${esc(x.sheet)}',${x.row},${x.col},'reject')">Татгалзах</button> `:``}<button class="btn btn-danger" onclick="removeEntry('${esc(x.sheet)}',${x.row},${x.col})">Устгах</button></td></tr>`).join("")||'<tr><td colspan="7">Мэдээлэл олдсонгүй</td></tr>'}</tbody></table>`+pagerHtml("entries",rows.length);}
async function pendingAction(sheet,row,col,action){const r=await Api.call("adminAction",{password:adminPassword,sheet,row,col,action});if(!r.success){alert(r.message);return;}load();}
async function removeEntry(sheet,row,col){if(!confirm("Энэ бүртгэлийг устгах уу?"))return;const r=await Api.call("adminRemove",{password:adminPassword,sheet,row,col});if(!r.success){alert(r.message);return;}load();}
// ---------- Pending бүртгэлийг олноор нь сонгож зөвшөөрөх / татгалзах ----------
const picked=new Set();let pickedFor=null,bulkBusy=false;
const pickKey=x=>x.sheet+"|"+x.row+"|"+x.col;
function pickBox(x){const k=pickKey(x);return `<input type="checkbox" class="pick" ${picked.has(k)?"checked":""} ${bulkBusy?"disabled":""} onchange="togglePick('${esc(k)}',this.checked)" style="width:18px;height:18px;vertical-align:middle;margin-right:8px">`;}
function visiblePending(){const f=$("sheetFilter").value,q=$("search").value.trim().toLowerCase();return adminRows.filter(x=>x.pending&&(f==="all"||x.sheet===f)&&(!q||`${x.no} ${x.ovog} ${x.ner} ${x.job}`.toLowerCase().includes(q)));}
function bulkBar(rows){
  if(pickedFor!==adminRows){picked.clear();pickedFor=adminRows;}
  const all=rows.filter(x=>x.pending);if(!all.length)return"";
  const n=all.filter(x=>picked.has(pickKey(x))).length,off=bulkBusy?"disabled":"",none=bulkBusy||!n?"disabled":"";
  return `<div class="bulk-bar" style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;padding:10px 0"><b>Pending: ${all.length}</b><span class="muted">сонгосон: ${n}</span><button class="btn btn-soft" ${off} onclick="pickAll()">Бүгдийг сонгох</button><button class="btn btn-soft" ${none} onclick="pickNone()">Сонголт болих</button><button class="btn btn-primary" ${none} onclick="bulkAction('approve')">Сонгосныг зөвшөөрөх (${n})</button><button class="btn btn-soft" ${none} onclick="bulkAction('reject')">Сонгосныг татгалзах</button>${bulkBusy?'<span class="muted">Хадгалж байна, түр хүлээнэ үү...</span>':""}</div>`;
}
function togglePick(k,on){if(on)picked.add(k);else picked.delete(k);render();}
function pickAll(){visiblePending().forEach(x=>picked.add(pickKey(x)));render();}
function pickNone(){picked.clear();render();}
async function bulkAction(action){
  const items=visiblePending().filter(x=>picked.has(pickKey(x))).map(x=>({sheet:x.sheet,row:x.row,col:x.col,no:String(x.no),date:String(x.date)}));
  if(bulkBusy||!items.length)return;
  if(!confirm(`${items.length} бүртгэлийг ${action==="approve"?"зөвшөөрөх":"татгалзах"} уу?`))return;
  bulkBusy=true;render();let done=0,skipped=0,error="";
  try{for(let i=0;i<items.length;i+=40){const r=await Api.call("adminBulkAction",{password:adminPassword,action,items:items.slice(i,i+40)});if(!r.success)throw new Error(r.message);done+=r.done;skipped+=r.skipped;}}
  catch(e){error=e.message;}
  bulkBusy=false;picked.clear();
  alert(`${done} бүртгэлийг ${action==="approve"?"зөвшөөрлөө":"татгалзлаа"}.`+(skipped?` ${skipped} нь өөрчлөгдсөн тул алгаслаа.`:"")+(error?`\nАлдаа: ${error}`:""));
  load();
}
// ---------- Нийт дүнгийн зөвшөөрөл ----------
let approvalRows=[];
async function loadApprovals(){$("approvalBox").innerHTML='<div class="notice info">Уншиж байна...</div>';try{const r=await Api.call("adminTotals",{password:adminPassword,periodOffset:Number($("adminPeriod").value||0)});if(!r.success)throw new Error(r.message);approvalRows=r.rows||[];renderApprovals();}catch(e){approvalRows=[];$("approvalAlert").innerHTML="";$("approvalBox").innerHTML=`<div class="notice error">${esc(e.message)}</div>`;}}
function renderApprovals(){
  const c={ok:0,no:0,none:0};approvalRows.forEach(x=>{if(x.status==="Зөвшөөрсөн")c.ok++;else if(x.status==="Зөвшөөрөөгүй")c.no++;else c.none++;});
  $("approvalCounts").textContent=`${c.ok} зөвшөөрсөн · ${c.no} зөвшөөрөөгүй · ${c.none} хариулаагүй`;
  const rej=approvalRows.filter(x=>x.status==="Зөвшөөрөөгүй");
  $("approvalAlert").innerHTML=rej.length?`<div class="notice error approval-alert">⚠️ <b>${rej.length} хүн нийт дүнгээ зөвшөөрөөгүй байна:</b> ${rej.map(x=>`<a href="#" onclick="focusApproval('${esc(x.no)}');return false">${esc(x.ovog)} ${esc(x.ner)}</a>${x.reason?` (${esc(x.reason)})`:""}`).join(", ")}</div>`:"";
  const f=$("approvalFilter").value,q=$("approvalSearch").value.trim().toLowerCase();
  const rows=approvalRows.filter(x=>(f==="all"||(f==="none"?!x.status:x.status===f))&&(!q||`${x.no} ${x.ovog} ${x.ner} ${x.job}`.toLowerCase().includes(q)));
  const badge=s=>s==="Зөвшөөрсөн"?'<span class="badge green">Зөвшөөрсөн</span>':s==="Зөвшөөрөөгүй"?'<span class="badge red">Зөвшөөрөөгүй</span>':'<span class="badge blue">Хариулаагүй</span>';
  $("approvalBox").innerHTML=`<table><thead><tr><th>№</th><th>Нэр</th><th>Албан тушаал</th><th>Нийт үнэ</th><th>Төлөв</th><th>Огноо</th><th>Шалтгаан</th><th>Үйлдэл</th></tr></thead><tbody>${pageRows("approvals",rows).map(x=>`<tr><td>${esc(x.no)}</td><td>${esc(x.ovog)} ${esc(x.ner)}</td><td>${esc(x.job)}</td><td><b>${Number(x.price||0).toLocaleString()}₮</b></td><td>${badge(x.status)}</td><td>${esc(x.date)}</td><td>${esc(x.reason)}</td><td><div class="approval-actions">${x.status!=="Зөвшөөрсөн"?`<button class="btn btn-primary" onclick="setApproval('${esc(x.no)}','Зөвшөөрсөн')">Зөвшөөрсөн</button>`:""}<button class="btn btn-soft" onclick="setApproval('${esc(x.no)}','Зөвшөөрөөгүй')">${x.status==="Зөвшөөрөөгүй"?"Шалтгаан засах":"Зөвшөөрөөгүй"}</button>${x.status?`<button class="btn btn-danger" onclick="setApproval('${esc(x.no)}','')">Устгах</button>`:""}</div></td></tr>`).join("")||'<tr><td colspan="8">Мэдээлэл олдсонгүй</td></tr>'}</tbody></table>`+pagerHtml("approvals",rows.length);
}
function focusApproval(no){$("approvalFilter").value="all";$("approvalSearch").value=no;pager.approvals.page=1;renderApprovals();$("approvalBox").scrollIntoView({behavior:"smooth",block:"center"});}
async function setApproval(no,status){
  const x=approvalRows.find(r=>String(r.no)===String(no));if(!x)return;const name=`${x.ovog} ${x.ner}`;let reason="";
  if(status===""){if(!confirm(`${name}-ийн хариуг устгаж "Хариулаагүй" болгох уу?\nАжилтан дахин хариулах боломжтой болно.`))return;}
  else if(status==="Зөвшөөрөөгүй"){const v=prompt(`${name} — Зөвшөөрөөгүй шалтгаан:`,x.reason||"");if(v===null)return;reason=v.trim();if(!reason){alert("Шалтгаан бичнэ үү");return;}}
  else if(!confirm(`${name}-ийн нийт дүнг "Зөвшөөрсөн" болгох уу?`))return;
  const r=await Api.call("adminTotalStatus",{password:adminPassword,no,periodOffset:Number($("adminPeriod").value||0),status,reason});alert(r.message);if(r.success)loadApprovals();
}
$("approvalFilter").onchange=$("approvalSearch").oninput=()=>{pager.approvals.page=1;renderApprovals();};

function adminToday(){const parts=new Intl.DateTimeFormat("en-CA",{timeZone:"Asia/Ulaanbaatar",year:"numeric",month:"2-digit",day:"2-digit"}).formatToParts(new Date()),x={};parts.forEach(p=>x[p.type]=p.value);return x.year+"-"+x.month+"-"+x.day;}

$("manualDate").value=adminToday();
$("manualType").onchange=()=>{const service=$("manualType").value==="service";$("manualAmountBox").classList.toggle("hidden",!service);$("manualQuantityBox").classList.toggle("hidden",service);};
$("manualAddBtn").onclick=async()=>{const btn=$("manualAddBtn");btn.disabled=true;$("manualMsg").innerHTML="";try{const r=await Api.call("adminAdd",{password:adminPassword,employeeNo:$("manualEmployee").value,date:$("manualDate").value,type:$("manualType").value,quantity:Number($("manualQuantity").value||1),amount:Number($("manualAmount").value||0)});if(!r.success)throw new Error(r.message);$("manualMsg").innerHTML=`<div class="notice ok">${esc(r.message)}</div>`;$("manualAmount").value="";await load();}catch(e){$("manualMsg").innerHTML=`<div class="notice error">${esc(e.message)}</div>`;}finally{btn.disabled=false;}};
$("adminLoginBtn").onclick=()=>{adminPassword=$("adminPassword").value;sessionStorage.setItem("akumaAdmin",adminPassword);load();};
$("refreshBtn").onclick=load;$("adminPeriod").onchange=load;$("sheetFilter").onchange=$("search").oninput=()=>{pager.entries.page=1;render();};if(adminPassword)load();

// ---------- Ажилтны профайл зураг (admin харна) ----------
let avatars={},avLoaded=false;
(()=>{const s=document.createElement("style");s.textContent=".av-sm{width:30px;height:30px;border-radius:50%;object-fit:cover;vertical-align:middle;margin-right:8px;display:inline-block;border:2px solid #dbeafe;background:#e2e8f0}";document.head.appendChild(s);})();
function avImg(no){const u=avatars[String(no)];return u?'<img class="av-sm" alt="" src="'+u+'">':'<span class="av-sm"></span>';}
function decorateAvatars(boxId,noIdx,nameIdx){document.querySelectorAll("#"+boxId+" tbody tr").forEach(tr=>{const td=tr.children;if(td.length<=nameIdx)return;td[nameIdx].insertAdjacentHTML("afterbegin",avImg(td[noIdx].textContent.trim()));});}
function loadAvatars(){if(avLoaded||!adminPassword)return;avLoaded=true;Api.call("adminAvatars",{password:adminPassword}).then(r=>{if(r&&r.success){avatars=r.avatars||{};render();if(approvalRows.length)renderApprovals();}else avLoaded=false;}).catch(()=>{avLoaded=false;});}
const _renderPlain=render;render=function(){_renderPlain();decorateAvatars("tableBox",1,2);loadAvatars();};
const _renderApprovalsPlain=renderApprovals;renderApprovals=function(){_renderApprovalsPlain();decorateAvatars("approvalBox",0,1);};
// ---------- Ажилтан нэмэх / засах / устгах ----------
let empRows=[],empEditing=null;
async function loadEmployees(){try{const r=await Api.call("adminEmployees",{password:adminPassword});if(!r.success)throw new Error(r.message);empRows=r.rows||[];renderEmployees();}catch(e){empRows=[];$("empBox").innerHTML=`<div class="notice error">${esc(e.message)}</div>`;}}
function renderEmployees(){
  const q=$("empSearch").value.trim().toLowerCase();
  const rows=empRows.filter(x=>!q||`${x.no} ${x.code} ${x.ovog} ${x.ner} ${x.job}`.toLowerCase().includes(q));
  $("empBox").innerHTML=`<table><thead><tr><th>№</th><th>Код</th><th>Нэр</th><th>Албан тушаал</th><th>Үйлдэл</th></tr></thead><tbody>${pageRows("employees",rows).map(x=>`<tr><td>${esc(x.no)}</td><td>${esc(x.code)}</td><td>${esc(x.ovog)} ${esc(x.ner)}</td><td>${esc(x.job)}</td><td><div class="approval-actions"><button class="btn btn-soft" onclick="editEmployee(${x.row})">Засах</button>${x.locked?"":`<button class="btn btn-danger" onclick="deleteEmployee(${x.row})">Устгах</button>`}</div></td></tr>`).join("")||'<tr><td colspan="5">Мэдээлэл олдсонгүй</td></tr>'}</tbody></table>`+pagerHtml("employees",rows.length);
}
function empForm(x){
  empEditing=x||null;
  $("empCode").value=x?x.code:"";$("empOvog").value=x?x.ovog:"";$("empNer").value=x?x.ner:"";$("empJob").value=x?x.job:"";$("empPassword").value="";
  $("empPassword").placeholder=x?"Хоосон бол хэвээр":"";$("empCode").disabled=!!(x&&x.locked);
  $("empSaveBtn").textContent=x?"Хадгалах":"Ажилтан нэмэх";$("empCancelBtn").classList.toggle("hidden",!x);
}
function editEmployee(row){const x=empRows.find(r=>r.row===row);if(!x)return;$("empMsg").innerHTML="";empForm(x);$("empCode").scrollIntoView({behavior:"smooth",block:"center"});}
async function saveEmployee(){
  const btn=$("empSaveBtn");btn.disabled=true;$("empMsg").innerHTML="";
  const x=empEditing,data={password:adminPassword,code:$("empCode").value.trim(),newPassword:$("empPassword").value.trim(),ovog:$("empOvog").value.trim(),ner:$("empNer").value.trim(),job:$("empJob").value.trim()};
  if(x){data.row=x.row;data.origCode=x.code;data.origNo=x.no;}
  try{const r=await Api.call("adminSaveEmployee",data);if(!r.success)throw new Error(r.message);empForm(null);$("empMsg").innerHTML=`<div class="notice ok">${esc(r.message)}</div>`;await load();}
  catch(e){$("empMsg").innerHTML=`<div class="notice error">${esc(e.message)}</div>`;}
  finally{btn.disabled=false;}
}
async function deleteEmployee(row){
  const x=empRows.find(r=>r.row===row);if(!x)return;
  if(!confirm(`${x.ovog} ${x.ner} (код ${x.code})-г ажилтны жагсаалтаас устгах уу?\nХоолны түүх хэвээр үлдэнэ.`))return;
  $("empMsg").innerHTML="";
  try{const r=await Api.call("adminDeleteEmployee",{password:adminPassword,row:x.row,origCode:x.code,origNo:x.no});if(!r.success)throw new Error(r.message);empForm(null);$("empMsg").innerHTML=`<div class="notice ok">${esc(r.message)}</div>`;await load();}
  catch(e){$("empMsg").innerHTML=`<div class="notice error">${esc(e.message)}</div>`;}
}
$("empSaveBtn").onclick=saveEmployee;$("empCancelBtn").onclick=()=>{empForm(null);$("empMsg").innerHTML="";};$("empSearch").oninput=()=>{pager.employees.page=1;renderEmployees();};
