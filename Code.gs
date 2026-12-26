const EMP_SHEET="Employees",FIT_SHEET="FitFood",SERVICE_SHEET="ServiceFood",HOOL_SHEET="Hool",BREAKFAST_SHEET="OglooniiTsai",LOG_SHEET="Logs";
const APP_TZ="Asia/Ulaanbaatar";

function getSpreadsheet_(){const active=SpreadsheetApp.getActiveSpreadsheet();if(!active)throw new Error("Apps Script-ийг үндсэн хоолны Google Sheet-ээс нээнэ үү");return active;}

function doGet(e){
  if(e&&e.parameter&&e.parameter.api==="1")return handleApi_(e);
  return ContentService.createTextOutput("AKUMA Food API ажиллаж байна");
}

function handleApi_(e){
  const callback=String(e.parameter.callback||"callback").replace(/[^a-zA-Z0-9_$]/g,"");
  let result;
  try{
    const p=JSON.parse(e.parameter.payload||"{}");
    switch(String(e.parameter.action||"")){
      case "login":result=loginUser(p.code,p.password);break;
      case "changePassword":result=changePassword(p);break;
      case "changeAvatar":result=changeAvatar(p);break;
      case "saveFood":result=saveFood(p);break;
      case "getMyTotal":result=getMyTotal(Object.assign({},p,requireEmployee_(p)));break;
      case "approveTotal":result=userApproveTotal(Object.assign({},p,requireEmployee_(p)));break;
      case "adminDashboard":requireAdmin_(p.password);result=getAdminDashboard(p.periodOffset);break;
      case "adminAvatars":requireAdmin_(p.password);result=adminAvatars();break;
      case "adminRemove":requireAdmin_(p.password);result=adminRemove(p);break;
      case "adminAction":requireAdmin_(p.password);result=adminAction(p);break;
      case "adminBulkAction":requireAdmin_(p.password);result=adminBulkAction(p);break;
      case "adminEmployees":requireAdmin_(p.password);result=adminEmployees();break;
      case "adminSaveEmployee":requireAdmin_(p.password);result=adminSaveEmployee(p);break;
      case "adminDeleteEmployee":requireAdmin_(p.password);result=adminDeleteEmployee(p);break;
      case "adminAdd":requireAdmin_(p.password);result=adminAddFood(p);break;
      case "adminTotals":requireAdmin_(p.password);result=adminListTotals(p);break;
      case "adminTotalStatus":requireAdmin_(p.password);result=adminSetTotalStatus(p);break;
      default:throw new Error("API action буруу байна");
    }
  }catch(err){result={success:false,message:err.message};}
  return ContentService.createTextOutput(callback+"("+JSON.stringify(result)+");").setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function setupSheets(){
  const ss=getSpreadsheet_();
  setupOneSheet_(ss,EMP_SHEET,false);[FIT_SHEET,SERVICE_SHEET,HOOL_SHEET,BREAKFAST_SHEET].forEach(n=>setupOneSheet_(ss,n,true));
  setupLogSheet_(ss);recalculateBreakfastPrices_();createTotalSheet();createGraphicSheet();
}

function requireAdmin_(password){const expected=PropertiesService.getScriptProperties().getProperty("ADMIN_PASSWORD");if(!expected)throw new Error("Apps Script Properties дээр ADMIN_PASSWORD тохируулна уу");if(String(password||"")!==expected)throw new Error("Admin нууц үг буруу байна");}
// Ажилтны код + нууц үгийг Employees sheet-ээр шалгаж, тухайн ажилтны мэдээллийг буцаана (өөр хүний дугаар илгээж болохгүй)
function requireEmployee_(p){const code=String(p.code||"").trim(),pw=String(p.password||"").trim();if(code&&pw){const sh=getSpreadsheet_().getSheetByName(EMP_SHEET),d=sh?sh.getDataRange().getDisplayValues():[];for(let i=1;i<d.length;i++)if(String(d[i][1]).trim()===code&&String(d[i][2]).trim()===pw)return{no:d[i][0],code:d[i][1],ovog:d[i][3],ner:d[i][4],job:d[i][5]};}throw new Error("Нэвтрэх мэдээлэл буруу байна. Гараад дахин нэвтэрнэ үү");}

function setupOneSheet_(ss,name,withDates){
  let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);
  if(sh.getLastRow()===0){let h=name===EMP_SHEET?["№","Код","Нууц үг","Овог","Нэр","Албан тушаал"]:["№","Овог","Нэр","Ажил үүрэг","Нийт"];
    sh.getRange(1,1,1,h.length).setNumberFormat("@").setValues([h]);styleHeader_(sh,h.length);}
  if(withDates&&!findTotalRow(sh)){const r=Math.max(sh.getLastRow()+1,2);sh.getRange(r,1).setValue("Нийт");}
}

function setupLogSheet_(ss){let sh=ss.getSheetByName(LOG_SHEET);if(!sh)sh=ss.insertSheet(LOG_SHEET);if(sh.getLastRow()===0){const h=["Огноо цаг","Үйлдэл","Ажилтны №","Хэрэглэгч","Дэлгэрэнгүй","Sheet","Мөр","Багана"];sh.getRange(1,1,1,h.length).setValues([h]);styleHeader_(sh,h.length);}}
function styleHeader_(sh,n){sh.getRange(1,1,1,n).setFontWeight("bold").setBackground("#17233c").setFontColor("white").setHorizontalAlignment("center");sh.setFrozenRows(1);}

function loginUser(code,password){
  const ss=getSpreadsheet_();let sh=ss.getSheetByName(EMP_SHEET);if(!sh){setupSheets();sh=ss.getSheetByName(EMP_SHEET);}
  const data=sh.getDataRange().getDisplayValues();
  for(let i=1;i<data.length;i++)if(String(data[i][1]).trim()===String(code||"").trim()&&String(data[i][2]).trim()===String(password||"").trim()){
    const user={no:data[i][0],code:data[i][1],ovog:data[i][3],ner:data[i][4],job:data[i][5],avatar:data[i][6]||""};writeLog_("LOGIN",user,"Амжилттай нэвтэрсэн");return{success:true,user};}
  writeLog_("LOGIN_FAILED",{no:String(code||""),ner:""},"Код эсвэл нууц үг буруу");return{success:false,message:"Код эсвэл нууц үг буруу байна"};
}

function saveFood(data){
  const lock=LockService.getScriptLock();if(!lock.tryLock(30000))return{success:false,message:"Сервер ачаалалтай байна, дахин оролдоно уу"};
  const cache=CacheService.getScriptCache(),reqId=String(data.requestId||"").replace(/[^a-zA-Z0-9_-]/g,"").slice(0,100);
  try{
    if(reqId){const done=cache.get("req_"+reqId);if(done)return JSON.parse(done);}
    const type=String(data.type||"").trim();if(!["fit","service","hool","ahool","breakfast"].includes(type))throw new Error("Хоолны төрөл буруу байна");
    const sheetName=type==="service"?SERVICE_SHEET:type==="breakfast"?BREAKFAST_SHEET:(type==="hool"||type==="ahool")?HOOL_SHEET:FIT_SHEET;
    const no=String(data.no||"").trim(),ner=String(data.ner||"").trim(),date=String(data.date||"").trim(),amount=Number(data.amount||0);
    if(!no||!ner||!date)throw new Error("Мэдээлэл дутуу байна");
    if(type==="service"&&(!Number.isFinite(amount)||amount<=0))throw new Error("ServiceFood үнэ оруулна уу");
    if(type==="breakfast"&&isBreakfastClosed_()){writeLog_("BREAKFAST_CLOSED",data,"10:00 цаг өнгөрсөн тул бүртгээгүй",BREAKFAST_SHEET);return{success:false,message:"Өглөөний цайны бүртгэл 10:00 цагт хаагдсан байна"};}
    const ss=getSpreadsheet_();let sh=ss.getSheetByName(sheetName);if(!sh){sh=ss.insertSheet(sheetName);setupOneSheet_(ss,sheetName,true);}
    const col=ensureDateColumn(sh,date);let totalRow=findTotalRow(sh);if(!totalRow){totalRow=Math.max(sh.getLastRow()+1,2);sh.getRange(totalRow,1).setValue("Нийт");}
    let row=findEmployeeRow(sh,no,totalRow),inserted=false;if(!row){sh.insertRowBefore(totalRow);row=totalRow;totalRow++;inserted=true;}
    const existing=String(sh.getRange(row,col).getDisplayValue()||"").trim();
    let value;
    if(type==="service")value=(Number(existing)||0)+amount;
    else if((type==="fit"||type==="hool"||type==="ahool")&&isAfterCutoff_())value="Pending:"+((Number(existing)||pendingCount_(existing))+1);
    else value=(Number(existing)||0)+1;
    sh.getRange(row,1,1,4).setValues([[no,String(data.ovog||""),ner,String(data.job||"")]]);sh.getRange(row,col).setValue(value);
    updateRowTotal(sh,row);updateTotalRow(sh);if(sheetName===BREAKFAST_SHEET&&inserted)recalculateBreakfastPrices_();const pending=String(value).indexOf("Pending")===0;writeLog_(pending?"PENDING_CREATED":"FOOD_SAVED",data,(pending?"Admin зөвшөөрөл хүлээж байна • Тоо: "+pendingCount_(value):"Нийт: "+value+" • "+date),sheetName,row,col);
    SpreadsheetApp.flush();
    // Total/Graphic sheet-ийг энд биш, rebuildReports trigger-ээр шинэчилнэ (хадгалалт удаашрахаас сэргийлнэ)
    PropertiesService.getScriptProperties().setProperty("REPORTS_DIRTY","1");
    const result={success:true,pending:pending,message:pending?"11:30 өнгөрсөн тул Admin зөвшөөрөл хүлээж байна":sheetName+" амжилттай хадгалагдлаа"};
    if(reqId)cache.put("req_"+reqId,JSON.stringify(result),21600);
    return result;
  }catch(err){return{success:false,message:err.message};}finally{lock.releaseLock();}
}

// Time-driven trigger: 5 минут тутамд. Шинэ бүртгэл эсвэл гар засвар байвал хоолны sheet-үүдийн "Нийт" (шинэ огноо, гараар нэмсэн мөр орно),
// Total, Total_History, Graphic-ийг шинэчилнэ.
function rebuildReports(){
  const props=PropertiesService.getScriptProperties();if(props.getProperty("REPORTS_DIRTY")!=="1"&&props.getProperty("HIDDEN_PERIOD")===getCurrentPeriod_().key)return; // шинэ хугацаа (26-нд) эхэлсэн бол бүртгэлгүй ч гэсэн дахин тооцно
  // Document lock: saveFood-ийн script lock-оос тусдаа тул rebuild удаан ч бүртгэлийг хаахгүй
  const lock=LockService.getDocumentLock();if(!lock||!lock.tryLock(1000))return;
  // Багана нуух нь зөвхөн шинэ хугацаа эхлэхэд нэг удаа: admin гараар ил гаргасан өмнөх сарын баганыг 5 минут тутам дахин нуухгүй
  try{props.deleteProperty("REPORTS_DIRTY");refreshPeriodColumns(props.getProperty("HIDDEN_PERIOD")===getCurrentPeriod_().key);createTotalSheet();createGraphicSheet();try{createFinanceSheet();}catch(fe){}}
  catch(err){props.setProperty("REPORTS_DIRTY","1");throw err;}
  finally{lock.releaseLock();}
}

// Sheet дээр гараар засахад (simple trigger): хоолны sheet эсвэл Employees засагдвал Total, Total_History, Graphic-ийг
// дараагийн rebuildReports (5 минут тутам) дээр шинэчлэхээр тэмдэглэж, засварыг Logs-д бичнэ. Код setValue хийхэд ажиллахгүй.
function onEdit(e){
  try{
    const sh=e&&e.range&&e.range.getSheet(),name=sh?sh.getName():"";
    if(name===TOTAL_SHEET||VIEW_SHEETS.hasOwnProperty(name)){if(handleTotalEdit_(e,sh,name))PropertiesService.getScriptProperties().setProperty("REPORTS_DIRTY","1");return;}
    if([FIT_SHEET,SERVICE_SHEET,HOOL_SHEET,BREAKFAST_SHEET,EMP_SHEET,ADJ_SHEET].indexOf(name)<0)return;
    PropertiesService.getScriptProperties().setProperty("REPORTS_DIRTY","1");
    if(name===EMP_SHEET||name===ADJ_SHEET)return; // нууц үг зэрэг мэдээллийг Logs-д бичихгүй
    const r=e.range.getRow(),c=e.range.getColumn(),multi=e.range.getNumRows()>1||e.range.getNumColumns()>1;
    const who=(e.user&&e.user.getEmail&&e.user.getEmail())||"Гараар";
    writeLog_("MANUAL_EDIT",{no:r>1?sh.getRange(r,1).getDisplayValue():"",ner:who},name+" • "+sh.getRange(1,c).getDisplayValue()+(multi?" • "+e.range.getA1Notation():"")+" • "+(e.oldValue===undefined?"":e.oldValue)+" → "+(multi?"олон нүд":(e.value===undefined?"":e.value)),name,r,c);
  }catch(err){}
}

// Нэг удаа гараар ажиллуулна: rebuildReports-ийг 5 минут тутам ажиллуулах trigger үүсгэнэ.
function installReportTrigger(){
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==="rebuildReports").forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("rebuildReports").timeBased().everyMinutes(5).create();
}

function isAfterCutoff_(){const hm=Utilities.formatDate(new Date(),APP_TZ,"HH:mm").split(":").map(Number);return hm[0]>11||(hm[0]===11&&hm[1]>30);}
function isBreakfastClosed_(){return false;} // Өглөөний цайны 10:00 цагийн хязгаарыг авсан

function getAdminDashboard(periodOffset){
  ensureTotalHistory_();
  const period=getPeriodByOffset_(periodOffset),ss=getSpreadsheet_(),rows=[],stats={fit:0,service:0,hool:0,breakfast:0,breakfastMoney:0,totalFood:0,totalMoney:0,all:0,pending:0,period:period.label};
  [FIT_SHEET,SERVICE_SHEET,HOOL_SHEET,BREAKFAST_SHEET].forEach(name=>{const sh=ss.getSheetByName(name);if(!sh)return;const data=sh.getDataRange().getDisplayValues();if(data.length<2)return;
    for(let r=1;r<data.length;r++){if(String(data[r][0]).trim().indexOf("Нийт")===0)continue;for(let c=4;c<data[0].length;c++){const v=String(data[r][c]||"").trim();if(!v||data[0][c]==="Нийт"||!isDateInPeriod_(data[0][c],period))continue;const pending=v.indexOf("Pending")===0;rows.push({sheet:name,row:r+1,col:c+1,no:data[r][0],ovog:data[r][1],ner:data[r][2],job:data[r][3],date:data[0][c],value:v,pending:pending});stats.all++;if(pending)stats.pending++;const n=Number(v)||0;if(name===FIT_SHEET)stats.fit+=n;if(name===SERVICE_SHEET)stats.service+=n;if(name===HOOL_SHEET)stats.hool+=n;if(name===BREAKFAST_SHEET)stats.breakfast+=n;}}}
  );stats.breakfastMoney=stats.breakfast*12000;stats.totalFood=stats.fit+stats.hool+stats.breakfast;stats.totalMoney=((stats.fit+stats.hool)*15000)+stats.service+stats.breakfastMoney;rows.sort((a,b)=>b.col-a.col||b.row-a.row);return{success:true,rows,stats,employees:getAdminEmployees_(),logs:getRecentLogs_(80)};
}

function getAdminEmployees_(){const sh=getSpreadsheet_().getSheetByName(EMP_SHEET);if(!sh||sh.getLastRow()<2)return[];return sh.getRange(2,1,sh.getLastRow()-1,6).getDisplayValues().filter(r=>String(r[0]||r[1]||"").trim()&&String(r[4]||"").trim()).map(r=>({no:String(r[0]||r[1]).trim(),ovog:r[3]||"",ner:r[4]||"",job:r[5]||"",label:String(r[0]||r[1]).trim()+" • "+(r[3]||"")+" "+(r[4]||"")+" • "+(r[5]||"")})).sort((a,b)=>String(a.no).localeCompare(String(b.no),"mn",{numeric:true}));}

function adminAddFood(p){const lock=LockService.getScriptLock();lock.waitLock(20000);try{const type=String(p.type||""),map={fit:FIT_SHEET,service:SERVICE_SHEET,hool:HOOL_SHEET,breakfast:BREAKFAST_SHEET},sheetName=map[type];if(!sheetName)return{success:false,message:"Хоолны төрөл буруу байна"};const employees=getAdminEmployees_(),emp=employees.find(x=>String(x.no)===String(p.employeeNo));if(!emp)return{success:false,message:"Ажилтан олдсонгүй"};const date=String(p.date||"").trim(),quantity=Math.max(1,Number(p.quantity)||1),amount=Number(p.amount)||0;if(type!=="service"&&quantity>20)return{success:false,message:"Хоолны тоо хэт их байна (дээд тал нь 20). ServiceFood бол үнийн дүнг \"үнийн дүн\" талбарт оруулна уу"};if(!date)return{success:false,message:"Огноо сонгоно уу"};if(type==="service"&&amount<=0)return{success:false,message:"ServiceFood үнийн дүн оруулна уу"};const ss=getSpreadsheet_();let sh=ss.getSheetByName(sheetName);if(!sh){setupOneSheet_(ss,sheetName,true);sh=ss.getSheetByName(sheetName);}const col=ensureDateColumn(sh,date);let totalRow=findTotalRow(sh),row=findEmployeeRow(sh,emp.no,totalRow);if(!row){sh.insertRowBefore(totalRow);row=totalRow;}const raw=String(sh.getRange(row,col).getDisplayValue()||"").trim(),existing=Number(raw)||pendingCount_(raw),newValue=existing+(type==="service"?amount:quantity);sh.getRange(row,1,1,4).setValues([[emp.no,emp.ovog,emp.ner,emp.job]]);sh.getRange(row,col).setValue(newValue);updateRowTotal(sh,row);updateTotalRow(sh);if(sheetName===BREAKFAST_SHEET)recalculateBreakfastPrices_();PropertiesService.getScriptProperties().setProperty("REPORTS_DIRTY","1"); // Total/Graphic-ийг rebuildReports 5 минутын дотор шинэчилнэ (хүсэлт удаашрахгүй)
writeLog_("ADMIN_MANUAL_ADD",{no:emp.no,ovog:emp.ovog,ner:emp.ner},sheetName+" • "+date+" • Нэмсэн: "+(type==="service"?amount+"₮":quantity)+" • Нийт: "+newValue,sheetName,row,col);return{success:true,message:emp.ovog+" "+emp.ner+" — "+sheetName+" дээр нэмэгдлээ"};}catch(err){return{success:false,message:err.message};}finally{lock.releaseLock();}}

function adminRemove(p){const allowed=[FIT_SHEET,SERVICE_SHEET,HOOL_SHEET,BREAKFAST_SHEET];if(!allowed.includes(String(p.sheet)))return{success:false,message:"Sheet буруу байна"};const sh=getSpreadsheet_().getSheetByName(p.sheet);if(!sh)return{success:false,message:"Sheet олдсонгүй"};const row=Number(p.row),col=Number(p.col);if(row<2||col<5||row>sh.getLastRow()||col>sh.getLastColumn())return{success:false,message:"Мөр/багана буруу байна"};const old=sh.getRange(row,col).getDisplayValue();sh.getRange(row,col).clearContent();updateRowTotal(sh,row);updateTotalRow(sh);if(p.sheet===BREAKFAST_SHEET)recalculateBreakfastPrices_();createTotalSheet();createGraphicSheet();writeLog_("ADMIN_REMOVE",{no:sh.getRange(row,1).getDisplayValue(),ner:"Admin"},p.sheet+" • "+old,p.sheet,row,col);return{success:true,message:"Устгалаа"};}

// Олон Pending бүртгэлийг нэг дор зөвшөөрөх/татгалзах. Мөр/багана шилжсэн байж болзошгүй тул № ба огноог тулгана.
function adminBulkAction(p){
  const action=String(p.action||"");if(action!=="approve"&&action!=="reject")return{success:false,message:"Үйлдэл буруу"};
  const items=(Array.isArray(p.items)?p.items:[]).slice(0,100),allowed=[FIT_SHEET,HOOL_SHEET],lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))return{success:false,message:"Сервер ачаалалтай байна, дахин оролдоно уу"};
  try{
    const ss=getSpreadsheet_(),touched={};let done=0,skipped=0;
    items.forEach(it=>{const name=String(it.sheet),sh=allowed.indexOf(name)>=0?ss.getSheetByName(name):null,row=Number(it.row),col=Number(it.col);
      if(!sh||!(row>=2)||!(col>=5)||row>sh.getLastRow()||col>sh.getLastColumn()){skipped++;return;}
      const current=String(sh.getRange(row,col).getDisplayValue()).trim(),no=String(sh.getRange(row,1).getDisplayValue()).trim(),date=String(sh.getRange(1,col).getDisplayValue()).trim();
      if(current.indexOf("Pending")!==0||no!==String(it.no).trim()||date!==String(it.date).trim()){skipped++;return;}
      sh.getRange(row,col).setValue(action==="approve"?pendingCount_(current):"Rejected");
      if(!touched[name])touched[name]={};touched[name][row]=true;done++;
      writeLog_(action==="approve"?"ADMIN_APPROVED":"ADMIN_REJECTED",{no:no,ner:"Admin"},name+" • "+date+" • Тоо: "+pendingCount_(current),name,row,col);
    });
    Object.keys(touched).forEach(name=>{const sh=ss.getSheetByName(name);Object.keys(touched[name]).forEach(r=>updateRowTotal(sh,Number(r)));updateTotalRow(sh);});
    if(done)PropertiesService.getScriptProperties().setProperty("REPORTS_DIRTY","1"); // Total/Graphic 5 минутын дотор нэг удаа шинэчлэгдэнэ
    return{success:true,done:done,skipped:skipped};
  }finally{lock.releaseLock();}
}
function adminAction(p){const allowed=[FIT_SHEET,HOOL_SHEET];if(!allowed.includes(String(p.sheet)))return{success:false,message:"Зөвхөн FitFood/Хоол Pending зөвшөөрнө"};const sh=getSpreadsheet_().getSheetByName(p.sheet),row=Number(p.row),col=Number(p.col),current=sh?String(sh.getRange(row,col).getDisplayValue()).trim():"";if(!sh||current.indexOf("Pending")!==0)return{success:false,message:"Pending бүртгэл олдсонгүй"};const value=p.action==="approve"?pendingCount_(current):p.action==="reject"?"Rejected":null;if(value===null)return{success:false,message:"Үйлдэл буруу"};sh.getRange(row,col).setValue(value);updateRowTotal(sh,row);updateTotalRow(sh);createTotalSheet();createGraphicSheet();writeLog_(p.action==="approve"?"ADMIN_APPROVED":"ADMIN_REJECTED",{no:sh.getRange(row,1).getDisplayValue(),ner:"Admin"},p.sheet+" • Тоо: "+pendingCount_(current),p.sheet,row,col);return{success:true,message:p.action==="approve"?"Зөвшөөрлөө":"Татгалзлаа"};}

function pendingCount_(value){const m=String(value||"").match(/^Pending(?::(\d+))?$/);return m?Math.max(1,Number(m[1])||1):0;}

function getCurrentPeriod_(){return getPeriodByOffset_(0);}
function getPeriodByOffset_(offset){const raw=Math.trunc(Number(offset)||0),safe=Math.max(-24,Math.min(0,raw)),now=new Date(Utilities.formatDate(new Date(),APP_TZ,"yyyy-MM-dd'T'HH:mm:ss"));let baseStart;if(now.getDate()>=26)baseStart=new Date(now.getFullYear(),now.getMonth(),26);else baseStart=new Date(now.getFullYear(),now.getMonth()-1,26);const start=new Date(baseStart.getFullYear(),baseStart.getMonth()+safe,26),end=new Date(start.getFullYear(),start.getMonth()+1,25);return{start:start,end:end,offset:safe,key:Utilities.formatDate(start,APP_TZ,"yyyy-MM-dd"),label:Utilities.formatDate(start,APP_TZ,"yyyy.MM.dd")+" – "+Utilities.formatDate(end,APP_TZ,"yyyy.MM.dd")};}
function isDateInCurrentPeriod_(value){return isDateInPeriod_(value,getCurrentPeriod_());}
function isDateInPeriod_(value,p){
  let d;
  if(value instanceof Date&&!isNaN(value.getTime()))d=new Date(value.getFullYear(),value.getMonth(),value.getDate());
  else{
    const text=String(value||"").trim();let a;
    if(/^\d{4}-\d{1,2}-\d{1,2}$/.test(text)){a=text.split("-").map(Number);d=new Date(a[0],a[1]-1,a[2]);}
    else if(/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(text)){a=text.split("/").map(Number);d=new Date(a[2],a[0]-1,a[1]);}
    else if(/^\d{1,2}\/\d{1,2}$/.test(text)){a=text.split("/").map(Number);let year=p.start.getFullYear();if(p.start.getFullYear()!==p.end.getFullYear()&&a[0]<p.start.getMonth()+1)year=p.end.getFullYear();d=new Date(year,a[0]-1,a[1]);}
    else return false;
  }
  return d>=p.start&&d<=p.end;
}

function writeLog_(action,user,detail,sheet,row,col){const ss=getSpreadsheet_();setupLogSheet_(ss);ss.getSheetByName(LOG_SHEET).appendRow([new Date(),action,String(user.no||""),[user.ovog,user.ner].filter(Boolean).join(" "),String(detail||""),sheet||"",row||"",col||""]);}
function getRecentLogs_(limit){const sh=getSpreadsheet_().getSheetByName(LOG_SHEET);if(!sh||sh.getLastRow()<2)return[];const start=Math.max(2,sh.getLastRow()-limit+1),v=sh.getRange(start,1,sh.getLastRow()-start+1,8).getDisplayValues();return v.reverse().map(x=>({time:x[0],action:x[1],user:x[3]||x[2],detail:x[4]}));}

function ensureDateColumn(sh,date){const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0],target=String(date);for(let i=0;i<h.length;i++)if(String(h[i])===target)return i+1;let total=h.indexOf("Нийт")+1;if(!total){total=sh.getLastColumn()+1;sh.getRange(1,total).setValue("Нийт");}let pos=total;if(/^\d{4}-\d{2}-\d{2}$/.test(target)){for(let i=4;i<total-1;i++){const hv=String(h[i]);if(/^\d{4}-\d{2}-\d{2}$/.test(hv)&&hv>target){pos=i+1;break;}}} // огнооны дарааллаар оруулна (ирээдүйн огноо урьдчилж нээгдсэн ч өнөөдрийн багана зөв байрлана)
sh.insertColumnBefore(pos);sh.getRange(1,pos).setNumberFormat("@").setValue(target);if(isDateInCurrentPeriod_(target))sh.showColumns(pos);return pos;}
function normalizeDate(v){if(v instanceof Date)return(v.getMonth()+1)+"/"+v.getDate();const t=String(v||"").trim();if(/^\d{4}-\d{1,2}-\d{1,2}$/.test(t)){const p=t.split("-");return Number(p[1])+"/"+Number(p[2]);}if(t.includes("/")){const p=t.split("/");return Number(p[p.length-2])+"/"+Number(p[p.length-1]);}return t;}
function findEmployeeRow(sh,no,totalRow){if(totalRow<=2)return null;const v=sh.getRange(2,1,totalRow-2,1).getDisplayValues();for(let i=0;i<v.length;i++)if(String(v[i][0]).trim()===String(no).trim())return i+2;return null;}
function findTotalRow(sh){if(sh.getLastRow()<1)return null;const v=sh.getRange(1,1,sh.getLastRow(),1).getDisplayValues();for(let i=0;i<v.length;i++)if(String(v[i][0]).trim()==="Нийт")return i+1;return null;}
// "Нийт" нь зөвхөн одоогийн 26–25 хугацааны огнооны баганыг нэмнэ (өмнөх сарын багана нуугдсан ч өгөгдөл хэвээр)
function periodSumFormula_(headers,tc,row,period){const cells=[];for(let c=5;c<tc;c++)if(isDateInPeriod_(headers[c-1],period))cells.push(getColumnLetter(c)+row);return cells.length?"=SUM("+cells.join(",")+")":"=0";}
function updateRowTotal(sh,row){const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0],tc=h.indexOf("Нийт")+1;if(!tc)return;sh.getRange(row,tc).setFormula(periodSumFormula_(h,tc,row,getCurrentPeriod_())).setNumberFormat("0");}
// Өдөр бүр (installPeriodTrigger): хоолны sheet бүрт одоогийн хугацааны огнооны баганыг харуулж, бусдыг нуух (устгахгүй),
// мөр бүрийн "Нийт"-ийг одоогийн хугацаагаар дахин тооцно. 26-нд шинэ хугацаа эхлэхэд sheet шинээр эхэлсэн мэт харагдана.
// onlyTotals=true үед баганыг нуух/харуулахгүй, зөвхөн "Нийт"-ийг дахин тооцно.
function refreshPeriodColumns(onlyTotals){
  const ss=getSpreadsheet_(),period=getCurrentPeriod_();
  [FIT_SHEET,SERVICE_SHEET,HOOL_SHEET,BREAKFAST_SHEET].forEach(name=>{const sh=ss.getSheetByName(name);if(!sh)return;
    const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0],tc=h.indexOf("Нийт")+1;if(tc<5)return;
    if(onlyTotals!==true)for(let c=5;c<tc;c++){if(isDateInPeriod_(h[c-1],period))sh.showColumns(c);else sh.hideColumns(c);}
    const tr=findTotalRow(sh);if(!tr||tr<=2)return;const f=[];for(let r=2;r<tr;r++)f.push([periodSumFormula_(h,tc,r,period)]);
    sh.getRange(2,tc,f.length,1).setFormulas(f).setNumberFormat("0");updateTotalRow(sh);
  });
  if(onlyTotals!==true)PropertiesService.getScriptProperties().setProperty("HIDDEN_PERIOD",period.key);
  return{success:true,period:period.label};
}
// Нэг удаа гараар ажиллуулна: refreshPeriodColumns-ийг өдөр бүр шөнө 00:10 орчим ажиллуулах trigger үүсгэнэ.
function installPeriodTrigger(){
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==="refreshPeriodColumns").forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("refreshPeriodColumns").timeBased().everyDays(1).atHour(0).nearMinute(10).create();
}
function updateTotalRow(sh){const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0],tc=h.indexOf("Нийт")+1;if(!tc)return;let tr=findTotalRow(sh);if(!tr){tr=Math.max(sh.getLastRow()+1,2);sh.getRange(tr,1).setValue("Нийт");}sh.getRange(tr,1).setValue("Нийт");sh.getRange(tr,2,1,3).clearContent();if(tc>=5){const n=tc-4,rng=sh.getRange(tr,5,1,n);if(tr<=2)rng.setValues([new Array(n).fill(0)]);else{const f=[];for(let c=5;c<=tc;c++){const l=getColumnLetter(c);f.push(`=SUM(${l}2:${l}${tr-1})`);}rng.setFormulas([f]).setNumberFormat("0");}}sh.getRange(tr,1,1,tc).setFontWeight("bold").setBackground("#fff2cc");if(sh.getName()===HOOL_SHEET||sh.getName()===FIT_SHEET)updateHoolPrices_(sh);if(sh.getName()===BREAKFAST_SHEET)updateHoolPriceRow_(sh,tr,tc,12000);}
// Hool, FitFood: "Нийт" (тоо)-ны хажууд "Нийт үнэ" (тоо × 15,000₮) баганыг бөглөнө
function updateHoolPrices_(sh){const h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0],tc=h.indexOf("Нийт")+1,tr=findTotalRow(sh);if(!tc||!tr)return;let pc=h.indexOf("Нийт үнэ")+1;if(!pc){pc=sh.getLastColumn()+1;if(pc>sh.getMaxColumns())sh.insertColumnAfter(sh.getMaxColumns());sh.getRange(1,tc,tr,1).copyTo(sh.getRange(1,pc,tr,1),{formatOnly:true});sh.getRange(1,pc).setValue("Нийт үнэ");sh.setColumnWidth(pc,120);}const tl=getColumnLetter(tc),pl=getColumnLetter(pc),f=[];for(let r=2;r<tr;r++)f.push([`=${tl}${r}*15000`]);f.push([tr>2?`=SUM(${pl}2:${pl}${tr-1})`:"=0"]);sh.getRange(2,pc,f.length,1).setFormulas(f).setNumberFormat("#,##0₮");updateHoolPriceRow_(sh,tr,tc);}
// Hool, FitFood, OglooniiTsai: "Нийт" мөрийн доор өдөр бүрийн "Нийт үнэ" мөр (тооцоонд орохгүй)
function updateHoolPriceRow_(sh,tr,tc,price){const pr=tr+1;if(pr>sh.getMaxRows())sh.insertRowAfter(tr);if(String(sh.getRange(pr,1).getDisplayValue()).trim()!=="Нийт үнэ"){if(sh.getRange(pr,1,1,sh.getLastColumn()).getDisplayValues()[0].some(x=>String(x).trim()!==""))sh.insertRowAfter(tr);sh.setColumnWidths(5,tc-4,70);sh.getRange(pr,1).setValue("Нийт үнэ");}const row=[];for(let c=5;c<=tc;c++)row.push("="+getColumnLetter(c)+tr+"*"+(price||15000));sh.getRange(pr,5,1,row.length).setFormulas([row]).setNumberFormat("#,##0₮");sh.getRange(pr,1,1,tc).setFontWeight("bold").setBackground("#fff2cc");}
function getColumnLetter(c){let s="";while(c>0){const t=(c-1)%26;s=String.fromCharCode(t+65)+s;c=(c-t-1)/26;}return s;}

function recalculateBreakfastPrices_(){const sh=getSpreadsheet_().getSheetByName(BREAKFAST_SHEET);if(!sh)return;let h=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0],totalCol=h.indexOf("Нийт")+1;if(!totalCol)return;let priceCol=h.indexOf("Нийт үнэ")+1;if(!priceCol){priceCol=sh.getLastColumn()+1;sh.getRange(1,priceCol).setValue("Нийт үнэ");}const totalRow=findTotalRow(sh),tl=getColumnLetter(totalCol),pl=getColumnLetter(priceCol);if(!totalRow)return;for(let r=2;r<totalRow;r++)sh.getRange(r,priceCol).setFormula(`=${tl}${r}*12000`).setNumberFormat("#,##0₮");sh.getRange(totalRow,priceCol).setFormula(totalRow>2?`=SUM(${pl}2:${pl}${totalRow-1})`:"=0").setNumberFormat("#,##0₮");}

// Ажилтан өөрийн нууц үгийг солино (Sheet дээр энгийн текстээр хадгална, SHA-256 ашиглахгүй)
function findEmployeeRow_(sh,code,password){const d=sh.getDataRange().getDisplayValues();for(let i=1;i<d.length;i++)if(String(d[i][1]).trim()===String(code||"").trim()&&String(d[i][2]).trim()===String(password||"").trim())return{row:i+1,data:d[i]};return null;}
function changePassword(p){
  const lock=LockService.getScriptLock();if(!lock.tryLock(30000))return{success:false,message:"Сервер ачаалалтай байна, дахин оролдоно уу"};
  try{
    const np=String(p.newPassword||"").trim();if(np.length<4)return{success:false,message:"Шинэ нууц үг хамгийн багадаа 4 тэмдэгт байна"};
    const sh=getSpreadsheet_().getSheetByName(EMP_SHEET),f=findEmployeeRow_(sh,p.code,p.password);
    if(!f)return{success:false,message:"Хуучин нууц үг буруу байна"};
    if(np===String(p.password).trim())return{success:false,message:"Шинэ нууц үг хуучинтай ижил байна"};
    sh.getRange(f.row,3).setNumberFormat("@").setValue(np);
    writeLog_("PASSWORD_CHANGE",{no:f.data[0],ovog:f.data[3],ner:f.data[4]},"Нууц үг солигдсон");
    return{success:true,message:"Нууц үг амжилттай солигдлоо"};
  }finally{lock.releaseLock();}
}
function changeAvatar(p){
  const av=String(p.avatar||"");if(!/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(av)||av.length>20000)return{success:false,message:"Зураг буруу эсвэл хэт том байна"};
  const sh=getSpreadsheet_().getSheetByName(EMP_SHEET),f=findEmployeeRow_(sh,p.code,p.password);
  if(!f)return{success:false,message:"Нэвтрэх мэдээлэл буруу байна"};
  if(sh.getRange(1,7).getDisplayValue()==="")sh.getRange(1,7).setValue("Зураг");
  sh.getRange(f.row,7).setNumberFormat("@").setValue(av);
  writeLog_("AVATAR_CHANGE",{no:f.data[0],ovog:f.data[3],ner:f.data[4]},"Зураг солигдсон");
  return{success:true,message:"Зураг амжилттай солигдлоо"};
}

// Admin: ажилтан бүрийн профайл зураг (дугаараар)
function adminAvatars(){const sh=getSpreadsheet_().getSheetByName(EMP_SHEET),d=sh?sh.getDataRange().getDisplayValues():[],m={};for(let i=1;i<d.length;i++)if(d[i][6])m[String(d[i][0])]=d[i][6];return{success:true,avatars:m};}

// ---------- Admin: ажилтан нэмэх / засах / устгах ----------
const REMOVED_SHEET="Employees_Removed";
// Санхүү / temka тусдаа тооцдог кодууд: код солих, устгах боломжгүй
function protectedCodes_(){return FINANCE_PEOPLE.concat(TEMKA_PEOPLE).map(String);}
function employeeData_(sh){const n=sh.getLastRow()-1;return n>0?sh.getRange(2,1,n,6).getDisplayValues():[];}
function adminEmployees(){const sh=getSpreadsheet_().getSheetByName(EMP_SHEET),prot=protectedCodes_();return{success:true,rows:employeeData_(sh).map((r,i)=>({row:i+2,no:r[0].trim(),code:r[1].trim(),ovog:r[3],ner:r[4],job:r[5],locked:prot.indexOf(r[1].trim())>=0})).filter(x=>x.no||x.code||x.ner)};}
// Шинэ №: хуучин хоолны түүхтэй холилдохгүйн тулд ашиглагдсан дугаарыг давтахгүй
function nextEmployeeNo_(ss){const used={};let max=0;employeeData_(ss.getSheetByName(EMP_SHEET)).forEach(r=>{const x=Number(r[0]);used[r[0].trim()]=1;if(x>max)max=x;});
  const rem=ss.getSheetByName(REMOVED_SHEET);if(rem&&rem.getLastRow()>1)rem.getRange(2,2,rem.getLastRow()-1,1).getDisplayValues().forEach(r=>used[r[0].trim()]=1);
  [FIT_SHEET,SERVICE_SHEET,HOOL_SHEET,BREAKFAST_SHEET].forEach(name=>{const sh=ss.getSheetByName(name);if(sh&&sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,1).getDisplayValues().forEach(r=>used[r[0].trim()]=1);});
  let no=max+1;while(used[String(no)])no++;return no;}
function findEmployeeForAdmin_(data,p){const row=Number(p.row),cur=data[row-2];if(!cur||cur[1].trim()!==String(p.origCode||"")||cur[0].trim()!==String(p.origNo||""))return null;return{row:row,no:cur[0].trim(),code:cur[1].trim(),ovog:cur[3],ner:cur[4],job:cur[5]};}
function adminSaveEmployee(p){const lock=LockService.getScriptLock();if(!lock.tryLock(30000))return{success:false,message:"Сервер завгүй байна, дахин оролдоно уу"};
  try{const clean=x=>String(x==null?"":x).trim().slice(0,80),code=clean(p.code),ovog=clean(p.ovog),ner=clean(p.ner),job=clean(p.job),pw=String(p.newPassword||"").trim(),editing=Number(p.row)>=2,prot=protectedCodes_();
    if(!ner)return{success:false,message:"Нэр оруулна уу"};
    if(!/^[0-9A-Za-z_-]{1,20}$/.test(code))return{success:false,message:"Код зөвхөн тоо, латин үсэг байна"};
    if([ovog,ner,job,pw].some(x=>/^[=+]/.test(x)))return{success:false,message:"Утга = эсвэл + тэмдгээр эхэлж болохгүй"};
    if(pw&&(pw.length<4||pw.length>40))return{success:false,message:"Нууц үг 4–40 тэмдэгт байна"};
    const ss=getSpreadsheet_(),sh=ss.getSheetByName(EMP_SHEET),data=employeeData_(sh);
    if(data.some((r,i)=>r[1].trim()===code&&i+2!==Number(p.row)))return{success:false,message:code+" кодтой ажилтан бүртгэлтэй байна"};
    if(editing){const cur=findEmployeeForAdmin_(data,p);if(!cur)return{success:false,message:"Жагсаалт өөрчлөгдсөн байна. Дахин ачаална уу"};
      if(cur.code!==code&&(prot.indexOf(cur.code)>=0||prot.indexOf(code)>=0))return{success:false,message:"Санхүү/temka-гийн кодыг солих боломжгүй"};
      sh.getRange(cur.row,2).setNumberFormat("@").setValue(code);sh.getRange(cur.row,4,1,3).setNumberFormat("@").setValues([[ovog,ner,job]]);
      if(pw)sh.getRange(cur.row,3).setNumberFormat("@").setValue(pw);
      if(cur.no&&(cur.ovog!==ovog||cur.ner!==ner||cur.job!==job))[FIT_SHEET,SERVICE_SHEET,HOOL_SHEET,BREAKFAST_SHEET].forEach(name=>{const f=ss.getSheetByName(name);if(!f||f.getLastRow()<2)return;f.getRange(2,1,f.getLastRow()-1,1).getDisplayValues().forEach((r,i)=>{if(r[0].trim()===cur.no)f.getRange(i+2,2,1,3).setValues([[ovog,ner,job]]);});});
      PropertiesService.getScriptProperties().setProperty("REPORTS_DIRTY","1");
      writeLog_("ADMIN_EMP_EDIT",{no:cur.no,ovog:ovog,ner:ner},"Код: "+code+(pw?" • нууц үг шинэчилсэн":""),EMP_SHEET,cur.row);return{success:true,message:ovog+" "+ner+" — хадгаллаа"};}
    if(!pw)return{success:false,message:"Нууц үг оруулна уу"};
    if(prot.indexOf(code)>=0)return{success:false,message:"Энэ кодыг ашиглах боломжгүй"};
    const no=nextEmployeeNo_(ss),row=sh.getLastRow()+1;
    if(row>sh.getMaxRows())sh.insertRowAfter(sh.getMaxRows());
    sh.getRange(row,2,1,5).setNumberFormat("@");sh.getRange(row,1,1,6).setValues([[no,code,pw,ovog,ner,job]]);
    writeLog_("ADMIN_EMP_ADD",{no:no,ovog:ovog,ner:ner},"Код: "+code,EMP_SHEET,row);return{success:true,message:ovog+" "+ner+" нэмэгдлээ (№"+no+")"};
  }catch(err){return{success:false,message:err.message};}finally{lock.releaseLock();}}
function adminDeleteEmployee(p){const lock=LockService.getScriptLock();if(!lock.tryLock(30000))return{success:false,message:"Сервер завгүй байна, дахин оролдоно уу"};
  try{const ss=getSpreadsheet_(),sh=ss.getSheetByName(EMP_SHEET),cur=findEmployeeForAdmin_(employeeData_(sh),p);
    if(!cur)return{success:false,message:"Жагсаалт өөрчлөгдсөн байна. Дахин ачаална уу"};
    if(protectedCodes_().indexOf(cur.code)>=0)return{success:false,message:"Санхүү/temka-гийн ажилтныг устгах боломжгүй"};
    let rem=ss.getSheetByName(REMOVED_SHEET);if(!rem)rem=ss.insertSheet(REMOVED_SHEET,ss.getNumSheets());
    if(rem.getLastRow()===0){const h=["Устгасан огноо","№","Код","Нууц үг","Овог","Нэр","Албан тушаал","Зураг"];rem.getRange(1,1,1,h.length).setValues([h]);styleHeader_(rem,h.length);}
    const vals=sh.getRange(cur.row,1,1,7).getDisplayValues()[0],r=rem.getLastRow()+1;
    rem.getRange(r,2,1,7).setNumberFormat("@").setValues([vals]);rem.getRange(r,1).setValue(new Date());
    sh.deleteRow(cur.row);
    writeLog_("ADMIN_EMP_REMOVE",{no:cur.no,ovog:cur.ovog,ner:cur.ner},"Код: "+cur.code+" • "+REMOVED_SHEET+" руу зөөв");return{success:true,message:cur.ovog+" "+cur.ner+" — устгалаа"};
  }catch(err){return{success:false,message:err.message};}finally{lock.releaseLock();}}
