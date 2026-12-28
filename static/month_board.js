(()=>{
"use strict";
const $=id=>document.getElementById(id), root=$("mb"), api=root.dataset.api;
let slots,labels,legacy;
const oldLabels="主食一 主食二 主食三 便當／燴主菜 主菜一・國小 主菜二・國中 主菜三 主菜四 主菜五 蔬食 副菜一 副菜二 副菜三 副菜四 副菜五 青菜 湯品 甜湯".split(" ");
const dots={p:"🟣",w:"⚪",b:"",g:"🟢",r:"🔴",y:"🟡",u:"❔","":""};
const el=(tag,t="",cls="")=>{const e=document.createElement(tag);e.textContent=t;e.className=cls;return e};
function button(t,fn,cls=""){const b=el("button",t,cls);b.type="button";b.onclick=fn;return b}
let board,B,F,s="",dirty=false,busy=false,timer,undo=[],loading=false;
const dates=()=>Object.keys(B.days).sort(), on=()=>dates().filter(d=>!B.off.includes(d));
const picks=(id,d)=>B.picks[id]?.[d]||[], dish=(d,i)=>F[B.days[d][i]];
const meats=ids=>[...new Set(ids.map(x=>F[x]?.m||"").join("").replaceAll("?",""))];
const week=d=>Math.floor((Date.parse(d)/86400000+3)/7);
const dateLabel=d=>d.slice(5).replace("-","/")+" "+"日一二三四五六"[new Date(d).getUTCDay()];
function info(x){
 const r=F[x];if(!r)return "";if(r.placeholder)return "固定類別 · 未連結配方";
 return (r.m==="?"?"肉類待核":r.m)+" "+(r.k==="主"?({"一般":"一般主菜","大塊肉":"塊主菜","散塊肉":"副主菜（散裝肉）"}[r.shape]||""):(r.shape&&r.shape!=="一般"?r.shape:""))+" "+(r.cook||"")+" "+r.l[1]
}
function dot(x){return dots[F[x]?.l[0]||""]}
async function send(method,payload,id){
 const headers={"X-Board":root.dataset.token,"Accept":"application/json"};
 let body;
 if(method==="POST")body=new URLSearchParams({...payload,_csrf_token:root.dataset.csrf});
 if(method==="PUT"){headers["Content-Type"]="application/json";body=JSON.stringify(payload)}
 let r;
 try{r=await fetch(api+(id?"?id="+encodeURIComponent(id):""),{method,headers,body})}
 catch{throw Error("網路連線中斷，請保留此頁並重試。")}
 if(r.status===409&&payload?.action==="delete")throw Error("菜單已變更或已刪除，請重新整理後核對。");
 if(r.status===409)throw Error("另一個視窗已更新，請保留畫面並另開核對，避免覆蓋。");
 if(r.status===401||(r.redirected&&new URL(r.url).pathname.endsWith("/login")))throw Error("請另開視窗登入團膳後再試。");
 if(r.status===403||r.redirected)throw Error(method==="POST"?"建檔驗證未通過，請重新整理再建立。":"驗證未通過，請保留未儲存的畫面。");
 if(!r.ok||!r.headers.get("Content-Type")?.includes("application/json"))throw Error("菜單請求失敗（HTTP "+r.status+"），請保留畫面。");
 return r.json()
}
async function save(){
 if(!dirty||busy)return;
 clearTimeout(timer);busy=true;dirty=false;$("save").textContent="儲存中…";
 try{
  const r=await send("PUT",{id:board.id,revision:board.revision,body:B});
  board.revision=r.revision;$("save").textContent=dirty?"待儲存":"已儲存";$("notice").textContent="";
 }catch(e){dirty=true;clearTimeout(timer);$("save").textContent="未儲存・重試";$("notice").textContent=e.message;busy=false;return}
 busy=false;if(dirty)timer=setTimeout(save,500)
}
function change(fn,record=true){
 if(record){undo.push(JSON.stringify(B));if(undo.length>12)undo.shift()}
 fn();dirty=true;clearTimeout(timer);timer=setTimeout(save,1200);$("save").textContent="待儲存";draw()
}
$("save").onclick=save;
$("undo").onclick=()=>{if(undo.length)change(()=>B=JSON.parse(undo.pop()),false)};
window.addEventListener("beforeunload",e=>{if(busy||dirty){e.preventDefault();e.returnValue=""}});
document.addEventListener("visibilitychange",()=>{if(document.hidden)save()});
const today=root.dataset.today.split("-").map(Number);
function infer(){
 const t=$("boardName").value.normalize("NFKC"), match=t.match(/(?:^|[^\d])(0?[1-9]|1[012])\s*月/);
 if(!match)return;
 const y=t.match(/(\d{3,4})\s*年/), m=Number(match[1]);
 const year=y?Number(y[1])+(y[1].length===3?1911:0):today[0]+Number(m<today[1]);
 $("month").value=year+"-"+String(m).padStart(2,"0")
}
$("month").value=(today[0]+Number(today[1]===12))+"-"+String(today[1]%12+1).padStart(2,"0");
$("boardName").oninput=infer;
const records=new Map(JSON.parse($("boardData").textContent).map(b=>[b.id,b]));
function renderList(){
 const rows=[...records.values()].sort((a,b)=>b.month.localeCompare(a.month)||b.id-a.id);
 $("boardCount").textContent=rows.length+" 份";
 $("noBoards").hidden=!!rows.length;
 $("boards").replaceChildren(...rows.map(b=>{
  const row=el("div","","record"),title=el("strong",b.name);
  const enter=button("開啟",()=>open(b.id),"primary");
  const remove=button("刪除",()=>deleteBoard(b,row),"remove");
  for(const control of [enter,remove])control.setAttribute("aria-label",control.textContent+" "+b.month+" "+b.name);
  row.append(el("span",b.month.replace("-"," 年 ")+" 月","period"),title,enter,remove);
  return row
 }))
}
renderList();
async function deleteBoard(b,row){
 if(loading||busy||dirty||$("library").hidden)return;
 if(!confirm("確定永久刪除 "+b.month+"「"+b.name+"」？\n這份總菜單及各校選菜紀錄都會刪除，無法復原。"))return;
 loading=true;row.inert=true;
 try{
  const result=await send("POST",{...b,action:"delete",confirm_delete:"1"});
  if(result.deleted!==b.id)throw Error("無法確認刪除結果，請重新整理核對。");
  records.delete(b.id);renderList();$("notice").textContent="";
 }catch(e){alert(e.message)}
 finally{loading=false;row.inert=false}
}
$("backToList").onclick=async()=>{
 if(loading||busy){$("notice").textContent="請等儲存或讀取完成再返回";return}
 if(dirty)await save();
 if(dirty||busy||loading)return;
 records.get(board.id).revision=board.revision;
 $("work").hidden=true;$("backToList").hidden=true;$("library").hidden=false;
 $("notice").textContent="";$("boardName").value="";renderList()
};
async function open(id,data){
 if(dirty||busy||loading){save();return}
 loading=true;$("notice").textContent=data?"正在排菜…":"讀取中…";$("library").inert=true;
 try{
  board=await send(data?"POST":"GET",data,id);slots=board.slots;legacy=slots.length===18;labels=board.labels||oldLabels;B=board.body;B.formats??={};F=board.foods;s="";undo=[];
  records.set(board.id,{id:board.id,name:board.name,month:board.month,revision:board.revision});
  $("work").hidden=false;$("library").hidden=true;$("backToList").hidden=false;$("notice").textContent="";
  $("backToList").scrollIntoView({block:"nearest"});
  $("schools").replaceChildren(...[{id:"",name:"總菜單"},...board.schools].map(a=>{
    const b=button(a.name,()=>{s=a.id;draw()});b.dataset.id=a.id;return b
  }));
  draw();$("sheet").scrollTo(0,0)
 }catch(e){$("notice").textContent=e.message}
 finally{loading=false;$("library").inert=false}
}
$("make").onsubmit=e=>{e.preventDefault();const name=$("boardName").value.trim();if(name)open(null,{name,month:$("month").value})};

function pop(t){
 $("caption").textContent=t;$("options").replaceChildren();$("popup").showModal();return $("options")
}
const close=()=>$("popup").close();$("closePop").onclick=close;
function swap(d,i){
 const id=B.days[d][i],r=F[id],o=pop(dateLabel(d)+"　"+labels[i]);
 const affected=board.schools.filter(a=>picks(a.id,d).includes(i)).map(a=>a.name);
 if(affected.length)o.append(el("p","已選此格的學校會同步更新："+affected.join("、"),"warn"));
 if(r&&!r.placeholder){
  const a=el("a","查看或修改菜色配方 ↗");
  a.href=root.dataset.recipes+"/"+id;a.target="_blank";a.rel="noopener";o.append(a)
 }
 const input=el("input"),list=el("div");input.placeholder="搜尋菜名或肉類";input.type="search";list.id="results";
 o.append(input,list);
 function replace(x){
  if(affected.length&&!confirm("確認更新 "+affected.length+" 校的選擇？"))return;
  close();change(()=>{B.days[d][i]=x;if(!x)for(const a of Object.values(B.picks))if(a[d])a[d]=a[d].filter(j=>j!==i)})
 }
 input.oninput=()=>{
  list.replaceChildren();
  for(const [x,a] of Object.entries(F))if(!a.placeholder&&a.k===slots[i]&&(legacy||!board.mainShapes[i]||a.shape===board.mainShapes[i])&&!B.days[d].includes(x)&&(a.n+a.m).includes(input.value.trim()))
   list.append(button(dot(x)+a.n+"　"+info(x),()=>replace(x)));
  if(!list.childElementCount)list.append(el("p","沒有符合的候選菜色"))
 };
 input.oninput();if(id)o.append(button("清空這格",()=>replace("")));input.focus()
}
function copy(ds,label){
 const o=pop("複製"+label+"到其他學校"),targets=[];
 for(const a of board.schools)if(a.id!==s){
  const l=el("label"),c=el("input");c.type="checkbox";l.append(c,a.name);o.append(l);targets.push([a.id,c])
 }
 const overwrite=el("input"),l=el("label");overwrite.type="checkbox";l.append(overwrite,"覆蓋已有選擇");
 o.append(el("hr"),l,el("p","略過停餐日和來源空白日，複製後各校仍可獨立修改。"));
 const msg=el("p");o.append(msg,button("確認複製",()=>{
  const jobs=[];
  for(const [t,c] of targets)if(c.checked)for(const d of ds)if(picks(s,d).length&&(overwrite.checked||!picks(t,d).length))jobs.push([t,d]);
  if(!jobs.length){msg.textContent="請勾選學校並確認有可複製的日期";return}
  if(overwrite.checked&&!confirm("即將寫入 "+jobs.length+" 筆學校日選擇，確定覆蓋？"))return;
  close();change(()=>{for(const [t,d] of jobs)(B.picks[t]??={})[d]=[...picks(s,d)]})
 },"primary"))
}
function group(i){return legacy&&i===9?"主":!legacy&&i===5?"散":slots[i]}
function format(){
 return B.formats[s]??(legacy?[0,4,...(B.double.includes(s)?[5]:[]),10,11,15,16]:[0,3,6,7,10,12])
}
function toggle(d,i){
 change(()=>{
  const a=picks(s,d),g=group(i),cap=format().filter(j=>group(j)===g).length;
  let next=a.filter(j=>j!==i);
  if(!a.includes(i)){
   const same=next.filter(j=>group(j)===g);
   if(g!=="副"&&cap===1&&same.length===1)next=next.filter(j=>j!==same[0]);
   next.push(i)
  }
  (B.picks[s]??={})[d]=next
 })
}
function editFormat(){
 const o=pop("選擇填入格式 · "+board.schools.find(a=>a.id===s).name),chosen=format(),inputs=[];
 o.append(el("p","勾選每天要帶入的欄位。儲存格式不會改動已選好的日期。"));
 for(const [label,start,end] of (legacy?[["主食",0,3],["主菜與蔬食",3,10],["副菜",10,15],["其他",15,18]]:[["主食",0,2],["主菜",2,6],["副菜",6,10],["其他",10,14]])){
  o.append(el("div",label,"fmtTitle"));
  for(let i=start;i<end;i++){
   const input=el("input"),l=el("label");input.type="checkbox";input.checked=chosen.includes(i);inputs.push(input);
   l.append(input,labels[i]);o.append(l)
  }
 }
 o.append(el("hr"),button("儲存格式",()=>{
  const fmt=inputs.flatMap((x,i)=>x.checked?[i]:[]);
  if(!fmt.length){alert("請至少選一個欄位");return}
  close();change(()=>B.formats[s]=fmt)
 },"primary"))
}
function fill(){
 const fmt=format(),empty=on().filter(d=>!picks(s,d).length);
 const ok=empty.filter(d=>fmt.every(i=>dish(d,i)));
 if(ok.length)change(()=>{
  B.formats[s]=[...fmt];
  for(const d of ok)(B.picks[s]??={})[d]=[...fmt]
 });
 const skipped=empty.filter(d=>!ok.includes(d));
 alert("已填入 "+ok.length+" 天。"+(skipped.length?"以下日期缺少指定菜色，已略過："+skipped.map(dateLabel).join("、"):""))
}
function rice(){
 const id=["白飯","白米飯","香Q白飯"].map(n=>Object.keys(F).find(k=>F[k].k==="飯"&&F[k].n.trim()===n)).find(Boolean);
 if(!id){alert("請先在菜色配方啟用白飯或白米飯");return}
 const ds=on().filter(d=>B.days[d][0]!==id);
 if(!ds.length){alert("主食一已是白飯");return}
 if(!confirm("將 "+ds.length+" 個供餐日的主食一改成白飯。白飯已在其他欄時會對調。各校已勾選的餐點會保留原菜名，未選用的主食可能被移除。確定套用？"))return;
 let skipped=0;
 change(()=>{
  for(const d of ds){
   const row=B.days[d],old=row[0],selected=Object.values(B.picks).some(a=>a[d]?.includes(0));
   let j=row.indexOf(id);
   if(j<0&&selected)j=(legacy?[1,2]:[1]).find(i=>!Object.values(B.picks).some(a=>a[d]?.includes(i)))??-1;
   if(j<0&&selected){skipped++;continue}
   row[0]=id;
   if(j>0){
    row[j]=old;
    for(const a of Object.values(B.picks))if(a[d])a[d]=a[d].map(i=>i===0?j:i===j?0:i)
   }
  }
 });
 if(skipped)alert(skipped+" 天的主食都已被選用，已略過。")
}
async function exportBoard(){
 if(busy){alert("正在儲存，請稍候再匯出");return}
 if(dirty)await save();
 if(busy||dirty)return;
 const o=pop("匯出 Excel");
 o.append(el("p","各校採振聲版型。份數依配方估算，缺資料請補填。送出前請核對烹調方式、三章一Q及肉品來源，並手動加粗過敏原。","warn"));
 const modes=[["master","月總表（含成本底色）"],["all","總表＋全部學校（分工作表）"]];
 if(s)modes.unshift([s,board.schools.find(a=>a.id===s).name+" · 僅本校"]);
 for(const [scope,name] of modes)o.append(button(name,async()=>{
  const query=new URLSearchParams({scope,id:board.id,revision:board.revision});
  const btns=[...o.querySelectorAll("button")];btns.forEach(b=>b.disabled=true);
  try{
   const r=await fetch(api+".xlsx?"+query);
   if(r.status===409)throw Error("菜單已被更新，請重新載入後匯出");
   if(!r.ok||r.redirected||!r.headers.get("Content-Type")?.includes("spreadsheetml"))throw Error("無法匯出，請確認登入狀態後重試");
   const a=el("a"),url=URL.createObjectURL(await r.blob());a.href=url;
   a.download=board.month+"_"+board.name+"_"+({"all":"總表及各校",master:"總表"}[scope]||board.schools.find(x=>x.id===scope).name)+".xlsx";
   document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);close()
  }catch(e){alert(e.message)}finally{btns.forEach(b=>b.disabled=false)}
 },"primary"))
}
function reminders(d,ds,flags){
 const when=new Date(d),dow=when.getUTCDay(),day=when.getUTCDate(),nth=Math.ceil(day/7);
 const last=day+7>new Date(Date.UTC(when.getUTCFullYear(),when.getUTCMonth()+1,0)).getUTCDate();
 const notes=[],schools=board.schools.filter(x=>!s||x.id===s);
 const rule=(key,yes,msg)=>{
  if(yes&&schools.some(x=>x.name.includes(key)&&!(key==="新勢"&&msg==="水果"&&x.name.includes("幼兒園"))))notes.push((s?"":key+" ")+msg)
 };
 if(dow===1)notes.push("不烤不炸 · 少前置");
 if(dow===3)notes.push("不排特餐");
 rule("信義",dow===2,"水果");
 rule("信義",dow===3,"甜湯 · 月選 3 次");
 rule("信義",dow===4&&nth===2,"豆奶");
 rule("中平",dow===1&&nth===2,"豆奶");
 rule("中平",dow===3,"水果");
 rule("中平",dow===5,"甜湯");
 rule("中平",dow===5&&last,"蔬食日");
 rule("新勢",dow===2,"水果");
 rule("新勢",dow===3&&last,"豆奶");
 rule("新勢",dow===5,"甜湯");
 rule("新勢",dow===2&&last,"蔬食日");
 rule("新明",dow===5,"水果");
 rule("新明",dow===3,"蔬食日、甜湯");
 rule("新明",dow===3&&last,"豆奶");
 rule("平鎮高中",dow===1&&nth===3,"豆奶");
 rule("明原",dow===3,"甜湯");
 rule("中央大學",dow===3,"甜湯");
 const items=day=>(s?picks(s,day):B.days[day].map((_,i)=>i)).map(i=>dish(day,i)).filter(Boolean);
 const list=items(d);
 if(dow===1&&list.some(x=>x.cook==="炸"||x.cook==="烤"))flags.push("有烤炸菜");
 if(dow===1&&list.some(x=>x.prep))flags.push("可能需提前備料");
 if(dow===3&&list.some(x=>x.shape==="特餐"))flags.push("含特餐");
 if(!s&&B.days[d].includes(""))flags.push("候選有空格");
 if(s&&list.length&&notes.some(x=>x.includes("甜湯")&&!x.includes("月選"))&&!list.some(x=>x.k==="甜"))flags.push("請核對甜湯");
 const days=ds.filter(x=>week(x)===week(d));
 if(d===days[Math.max(0,days.length-2)]){
  const menus=days.map(items);
  const mains=menus.flat().filter(x=>x.k==="主");
  if(!s||mains.length){
   if(!mains.some(x=>x.m==="魚"))notes.push("本週核對魚類");
   if(!mains.some(x=>x.shape==="大塊肉"))notes.push("本週核對大塊肉");
   const pair=menus.some(xs=>xs.some(x=>x.shape==="大塊肉"||/虱目魚排/.test(x.n))&&xs.some(x=>x.shape==="散塊肉"||x.shape==="特餐"));
   notes.push(pair?"核對幸福餐份量":"本週核對幸福餐組合");
   if(s){
    const counts=[["油炸",x=>x.f],["全穀半成品",x=>x.semi==="全穀類"],["豆魚蛋肉半成品",x=>x.semi==="豆魚蛋肉類"]];
    for(const [title,test] of counts){
     const n=menus.flat().filter(test).length;
     const monthN=ds.reduce((total,x)=>total+items(x).filter(test).length,0);
     if(n||monthN)notes.push(title+" 週 "+n+"／月 "+monthN+" 道")
    }
   }
  }
 }
 return notes
}

function draw(){
 const sheet=$("sheet"),pos=[sheet.scrollLeft,sheet.scrollTop],ds=on();
 for(const b of $("schools").children)b.setAttribute("aria-pressed",String(b.dataset.id===s));
 $("current").textContent=board.month+" · "+board.name+" ｜ "+(s?"選菜中 · "+board.schools.find(a=>a.id===s).name:"總菜單 · 點菜名換菜");
 $("undo").disabled=!undo.length;
 $("tools").replaceChildren();
 if(s){
  $("tools").append(button("選擇格式",editFormat),button("填入空白日",fill,"primary"),button("複製整月",()=>copy(ds,"整月")),
    el("small","套用欄位 · "+format().map(i=>labels[i]).join("、")))
 }else $("tools").append(button("主食一套用白飯",rice))
 if(legacy)$("tools").append(button("舊稿 · 另建 14 欄",()=>{
  const name=prompt("另建同月份的總菜單，會重新排菜並轉換各校欄位格式。保留停餐日，原稿與原有勾選不變，新稿需重新勾選。",board.name.slice(0,70)+"（14欄）");
  if(name?.trim()&&name.trim()!==board.name&&name.trim().length<=80)open(null,{name:name.trim(),month:board.month,source:board.id})
 },"primary"))
 $("tools").append(button("匯出 Excel",exportBoard,"primary"))
 const head=el("tr");for(const n of ["日期","今日提醒",...labels])head.append(el("th",n));$("heads").replaceChildren(head);
 const frag=document.createDocumentFragment();let prev=meats(board.prev[s]||[]),complete=0,warnings=0,lastWeek;
 for(const d of dates()){
  const tr=el("tr"),cell=el("td"),off=B.off.includes(d),a=picks(s,d);
  cell.append(el("b",dateLabel(d)),el("br"));tr.append(cell);
  if(!s)cell.append(button(off?"恢復供餐":"設停餐",()=>change(()=>{B.off=off?B.off.filter(x=>x!==d):[...B.off,d]}),"mini"));
  if(off){const td=el("td","全校停餐 · 原選擇已保留");td.colSpan=slots.length+1;tr.append(td);frag.append(tr);continue}
  const flags=[];
  if(s){
   const mains=a.filter(i=>slots[i]==="主"),current=meats(mains.map(i=>B.days[d][i]));
   const repeat=current.filter(m=>prev.includes(m));
   if(repeat.length)flags.push("連續"+repeat.join("、")+"肉，建議換菜");
   if(mains.some(i=>dish(d,i)?.m==="?"))flags.push("肉類待核");
   if(a.length)complete++;
   if(a.filter(i=>dish(d,i)?.f).length>1)flags.push("多道炸物");
   if(a.filter(i=>["r","p"].includes(dish(d,i)?.l[0])).length>1)flags.push("多道高或超高成本");
   if(a.length)prev=current;
   cell.append(button("複製日",()=>copy([d],dateLabel(d)),"mini"));
   if(lastWeek!==week(d))cell.append(button("複製週",()=>copy(ds.filter(x=>week(x)===week(d)),"本週"),"mini"));
   lastWeek=week(d)
  }
  if(!legacy&&B.days[d].some((id,i)=>id&&F[id]&&board.mainShapes[i]&&F[id].shape!==board.mainShapes[i]&&(!s||a.includes(i))))flags.push("配方型態已改，請換菜");
  if(B.days[d].some((id,i)=>id&&!F[id]&&(!s||a.includes(i))))flags.push("菜色已停用");
  const remindersCell=el("td","","dailyNote");tr.append(remindersCell);
  for(const msg of reminders(d,ds,flags))remindersCell.append(el("div",msg));
  if(flags.length){warnings++;remindersCell.append(el("div","⚠ "+flags.join(" · "),"warn"))}
  B.days[d].forEach((x,i)=>{
   const td=el("td"),r=F[x],selected=s&&a.includes(i);
   const b=button((s?(selected?"☑ ":"☐ "):"")+dot(x)+(r?.n||(x?"已停用":"＋")),()=>s?toggle(d,i):swap(d,i),
      "dish "+(r?.l[0]||"")+(selected?" chosen":""));
   if(!s&&!legacy&&i===10){b.disabled=true;b.title="青菜依星期固定"}
   if(s){b.disabled=!r&&!selected;b.setAttribute("aria-pressed",String(!!selected))}
   if(r)b.append(el("small",info(x)));
   td.append(b);tr.append(td)
  });
  frag.append(tr)
 }
 $("summary").textContent=(s?"已填 "+complete+" 天 · 空白 "+(ds.length-complete)+" 天":ds.length+" 個供餐日")+(warnings?" · "+warnings+" 天提醒":"");
 $("rows").replaceChildren(frag);sheet.scrollTo(...pos)
}
})();
