(()=>{
"use strict";
const $=id=>document.getElementById(id), root=$("mb"), api=root.dataset.api;
const slots="飯飯飯主主主主主主蔬副副副副副青湯甜";
const labels="主食一 主食二 主食三 便當／燴主菜 主菜一・國小 主菜二・國中 主菜三 主菜四 主菜五 蔬食 副菜一 副菜二 副菜三 副菜四 副菜五 青菜 湯品 甜湯".split(" ");
const dots={g:"🟢",r:"🔴",y:"🟡",u:"⚪","":""};
const el=(tag,t="",cls="")=>{const e=document.createElement(tag);e.textContent=t;e.className=cls;return e};
function button(t,fn,cls=""){const b=el("button",t,cls);b.type="button";b.onclick=fn;return b}
let board,B,F,s="",dirty=false,busy=false,timer,undo=[],loading=false;
const dates=()=>Object.keys(B.days).sort(), on=()=>dates().filter(d=>!B.off.includes(d));
const picks=(id,d)=>B.picks[id]?.[d]||[], dish=(d,i)=>F[B.days[d][i]];
const meats=ids=>[...new Set(ids.map(x=>F[x]?.m||"").join("").replaceAll("?",""))];
const week=d=>Math.floor((Date.parse(d)/86400000+3)/7);
const dateLabel=d=>d.slice(5).replace("-","/")+" "+"日一二三四五六"[new Date(d).getUTCDay()];
function info(x){
 const r=F[x];if(!r)return "";
 return (r.m==="?"?"肉類待核":r.m)+(r.f?" 炸物":"")+" "+(B.colors[x]?"手動":r.l[1])
}
function dot(x){return dots[B.colors[x]||F[x]?.l[0]||""]}
async function send(method,payload,id){
 const headers={"X-Board":root.dataset.token,"Accept":"application/json"};
 let body;
 if(method==="POST")body=new URLSearchParams({...payload,_csrf_token:root.dataset.csrf});
 if(method==="PUT"){headers["Content-Type"]="application/json";body=JSON.stringify(payload)}
 let r;
 try{r=await fetch(api+(id?"?id="+encodeURIComponent(id):""),{method,headers,body})}
 catch{throw Error("網路連線中斷，請保留此頁並重試。")}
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
async function open(id,data){
 if(dirty||busy||loading){$("boards").value=board?.id||"";save();$("notice").textContent="請等儲存完成後再切換月份";return}
 if(!id&&!data){$("work").hidden=true;$("make").hidden=false;return}
 loading=true;$("notice").textContent=data?"正在排菜…":"讀取中…";$("boards").disabled=true;$("make").querySelector("button").disabled=true;
 try{
  board=await send(data?"POST":"GET",data,id);B=board.body;F=board.foods;s="";undo=[];
  if(!Array.from($("boards").options).some(o=>o.value==board.id))$("boards").add(new Option(board.month+" · "+board.name,board.id),1);
  $("boards").value=board.id;$("work").hidden=false;$("make").hidden=true;$("notice").textContent="";
  $("schools").replaceChildren(...[{id:"",name:"總菜單"},...board.schools].map(a=>{
    const b=button(a.name,()=>{s=a.id;draw()});b.dataset.id=a.id;return b
  }));
  draw();$("sheet").scrollTo(0,0)
 }catch(e){$("notice").textContent=e.message;$("boards").value=board?.id||""}
 finally{loading=false;$("boards").disabled=false;$("make").querySelector("button").disabled=false}
}
$("make").onsubmit=e=>{e.preventDefault();const name=$("boardName").value.trim();if(name)open(null,{name,month:$("month").value})};
$("boards").onchange=e=>open(e.target.value);
function pop(t){
 $("caption").textContent=t;$("options").replaceChildren();$("popup").showModal();return $("options")
}
const close=()=>$("popup").close();$("closePop").onclick=close;
function swap(d,i){
 const id=B.days[d][i],r=F[id],o=pop(dateLabel(d)+"　"+labels[i]);
 const affected=board.schools.filter(a=>picks(a.id,d).includes(i)).map(a=>a.name);
 if(affected.length)o.append(el("p","已選此格的學校會同步更新："+affected.join("、"),"warn"));
 if(r?.l[0]){
  o.append(el("p",r.n+" · "+info(id)+"　指定本稿同一道菜的燈號"));
  for(const k of ["g","y","r",""])o.append(button(dots[k]||"回自動",()=>{close();change(()=>{if(k)B.colors[id]=k;else delete B.colors[id]})}))
 }
 const input=el("input"),list=el("div");input.placeholder="搜尋菜名或肉類";input.type="search";list.id="results";
 o.append(input,list);
 function replace(x){
  if(affected.length&&!confirm("確認更新 "+affected.length+" 校的選擇？"))return;
  close();change(()=>{B.days[d][i]=x;if(!x)for(const a of Object.values(B.picks))if(a[d])a[d]=a[d].filter(j=>j!==i)})
 }
 input.oninput=()=>{
  list.replaceChildren();
  for(const [x,a] of Object.entries(F))if(a.k===slots[i]&&!B.days[d].includes(x)&&(a.n+a.m).includes(input.value.trim()))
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
  if(jobs.some(([t,d])=>picks(s,d).filter(i=>group(i)==="主").length>(B.double.includes(t)?2:1))){
   msg.textContent="雙主菜無法整份複製到單主菜學校，請先調整該校規格";return
  }
  if(!jobs.length){msg.textContent="請勾選學校並確認有可複製的日期";return}
  if(overwrite.checked&&!confirm("即將寫入 "+jobs.length+" 筆學校日選擇，確定覆蓋？"))return;
  close();change(()=>{for(const [t,d] of jobs)(B.picks[t]??={})[d]=[...picks(s,d)]})
 },"primary"))
}
function group(i){return i===9?"主":slots[i]}
function toggle(d,i){
 change(()=>{
  let a=picks(s,d),g=group(i);
  if(a.includes(i))a=a.filter(j=>j!==i);
  else{
   let same=a.filter(j=>group(j)===g);
   if(g!=="副"&&same.length>=(g==="主"&&B.double.includes(s)?2:1))a=a.filter(j=>j!==same[0]);
   a=[...a,i]
  }
  (B.picks[s]??={})[d]=a
 })
}
function draw(){
 const sheet=$("sheet"),pos=[sheet.scrollLeft,sheet.scrollTop],ds=on(),dual=B.double.includes(s);
 for(const b of $("schools").children)b.setAttribute("aria-pressed",String(b.dataset.id===s));
 $("current").textContent=s?"選菜中 · "+board.schools.find(a=>a.id===s).name:"總菜單 · 點菜名換菜";
 $("undo").disabled=!undo.length;
 $("tools").replaceChildren();
 if(s){
  $("tools").append(button(dual?"雙主菜 ✓":"單主菜 ✓",()=>{
   if(dual&&dates().some(d=>picks(s,d).filter(i=>group(i)==="主").length>1)&&!confirm("切回單主菜將保留每天第一道主菜，確定？"))return;
   change(()=>{
    B.double=dual?B.double.filter(x=>x!==s):[...B.double,s];
    if(dual)for(const d of dates()){
     const p=picks(s,d),main=p.find(i=>group(i)==="主");
     if(p.length)B.picks[s][d]=p.filter(i=>group(i)!=="主"||i===main)
    }
   })
  }),button("填入空白日",()=>{
   change(()=>{for(const d of ds)if(!picks(s,d).length)(B.picks[s]??={})[d]=[0,4,...(dual?[5]:[]),10,11,15,16].filter(i=>dish(d,i))})
  }),button("複製整月",()=>copy(ds,"整月")),el("small","預設一主食、兩副菜、青菜、湯。肉類為標記或食材推估。"))
 }
 const head=el("tr");for(const n of ["日期",...labels])head.append(el("th",n));$("heads").replaceChildren(head);
 const frag=document.createDocumentFragment();let prev=meats(board.prev[s]||[]),complete=0,warnings=0,lastWeek;
 for(const d of dates()){
  const tr=el("tr"),cell=el("td"),off=B.off.includes(d),a=picks(s,d);
  cell.append(el("b",dateLabel(d)),el("br"));tr.append(cell);
  if(!s)cell.append(button(off?"恢復供餐":"設停餐",()=>change(()=>{B.off=off?B.off.filter(x=>x!==d):[...B.off,d]}),"mini"));
  if(off){const td=el("td","全校停餐 · 原選擇已保留");td.colSpan=18;tr.append(td);frag.append(tr);continue}
  const flags=[];
  if(s){
   const mains=a.filter(i=>group(i)==="主"),current=meats(mains.map(i=>B.days[d][i]));
   const repeat=current.filter(m=>prev.includes(m));
   if(repeat.length)flags.push("連續"+repeat.join("、")+"肉，建議換菜");
   if(mains.some(i=>dish(d,i)?.m==="?"))flags.push("肉類待核");
   if(mains.length!==(dual?2:1)||a.filter(i=>group(i)==="副").length<2||[..."飯青湯"].some(k=>!a.some(i=>group(i)===k)))flags.push("未選齊");
   else complete++;
   if(a.filter(i=>dish(d,i)?.f).length>1)flags.push("多道炸物");
   if(a.filter(i=>(B.colors[B.days[d][i]]||dish(d,i)?.l[0])==="r").length>1)flags.push("多道紅燈");
   if(a.length)prev=current;
   cell.append(button("複製日",()=>copy([d],dateLabel(d)),"mini"));
   if(lastWeek!==week(d))cell.append(button("複製週",()=>copy(ds.filter(x=>week(x)===week(d)),"本週"),"mini"));
   lastWeek=week(d)
  }
  if(B.days[d].some((id,i)=>id&&!F[id]&&(!s||a.includes(i))))flags.push("菜色已停用");
  if(flags.length){warnings++;cell.append(el("div","⚠ "+flags.join(" · "),"warn"))}
  B.days[d].forEach((x,i)=>{
   const td=el("td"),r=F[x],selected=s&&a.includes(i);
   const b=button((s?(selected?"☑ ":"☐ "):"")+dot(x)+(r?.n||(x?"已停用":"＋")),()=>s?toggle(d,i):swap(d,i),
      "dish "+(B.colors[x]||r?.l[0]||"")+(selected?" chosen":""));
   if(s){b.disabled=!r&&!selected;b.setAttribute("aria-pressed",String(!!selected))}
   if(r)b.append(el("small",info(x)));
   td.append(b);tr.append(td)
  });
  frag.append(tr)
 }
 $("summary").textContent=(s?complete+"/"+ds.length+" 天選齊":ds.length+" 個供餐日")+(warnings?" · "+warnings+" 天提醒":"");
 $("rows").replaceChildren(frag);sheet.scrollTo(...pos)
}
})();
