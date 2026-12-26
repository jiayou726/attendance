(()=>{
const base=document.querySelector(".me");
if(!base)return;
const cfg=JSON.parse(base.querySelector(".me-config").textContent),changes={},save=base.querySelector(".me-save"),status=base.querySelector("[role=status]");
const colors={g:"🟢 低",y:"🟡 中",r:"🔴 高",u:"⚪ 待確認"};
function el(tag,text,cls=""){const e=document.createElement(tag);e.textContent=text;e.className=cls;return e}
function btn(text,click){const b=el("button",text,"me-open");b.type="button";b.onclick=click;return b}
function sync(){
 const n=Object.keys(changes).length;save.disabled=!n;save.textContent=n?"儲存 "+n+" 道修改":"儲存修改";
 base.classList.toggle("pending",!!n);status.textContent=n?"尚未儲存":""
}
for(const row of document.querySelectorAll(".me-row")){
 const p=JSON.parse(row.dataset.pref),id=row.dataset.id,detail=base.contains(row);
 let cat=p.cat||"其他",values={...p.saved},checked=p.state==="已確認";
 function display(k,v){
  if(k==="cost")return colors[v];
  if(k==="shape"&&cat==="主菜")return ({"一般":"一般主菜","大塊肉":"塊主菜","散塊肉":"副主菜（散裝肉）"})[v]||v;
  return v
 }
 function track(){
  changes[id]={before:p.saved,original:p.cat,cat,values,checked};
  row.classList.add("edited");sync()
 }
 function reset(){
  delete changes[id];cat=p.cat||"其他";values={...p.saved};checked=p.state==="已確認";row.classList.remove("edited");sync();detail?edit():preview()
 }
 function preview(){
  const t=[cat,...Object.entries(p.values).map(([k,v])=>display(k,v)||"待補")];
  row.replaceChildren(el("span",t.join(" · "),"me-value"),el("small",p.state+(p.source?" · "+p.source:"")),btn("修改",edit));
  if(!checked)row.append(btn("確認",()=>{checked=true;track();edit()}))
 }
 function field(label,options,value,action){
  const wrap=el("label",label),select=el("select","");
  for(const [v,t] of options)select.add(new Option(t,v));
  select.value=value;select.onchange=()=>action(select.value);
  wrap.append(select);row.append(wrap)
 }
 function edit(){
  row.replaceChildren();
  field("菜色分類",Object.keys(cfg.apply).map(x=>[x,x]),cat,v=>{
   cat=v;const allowed=cfg.apply[cat].split(" ");
   values=Object.fromEntries(Object.entries(values).filter(([k])=>allowed.includes(k)&&k!=="shape"));
   checked=false;track();edit()
  });
  for(const k of cfg.apply[cat].split(" ")){
   const auto=cat===p.cat?display(k,p.auto[k]):"儲存後更新";
   const options=k==="shape"?cfg.shapes[cat]:cfg.options[k];
   field(cfg.fields[k],[["","自動 · "+(auto||"待補")],...options.map(v=>[v,display(k,v)])],values[k]||"",v=>{
    if(v)values[k]=v;else delete values[k];checked=false;track();confirmBtn.textContent="確認"
   })
  }
  const confirmBtn=btn(checked?"已確認 ✓":"確認",()=>{checked=!checked;track();edit()});
  row.append(confirmBtn,btn("取消",reset))
 }
 detail?edit():preview()
}
window.addEventListener("beforeunload",e=>{if(Object.keys(changes).length){e.preventDefault();e.returnValue=""}});
save.onclick=async()=>{
 const ids=Object.keys(changes);
 if(!ids.length)return;
 save.disabled=true;status.textContent="儲存中…";
 document.querySelectorAll(".me-row").forEach(e=>e.inert=true);
 try{
  for(let i=0;i<ids.length;i+=100){
   const batch=ids.slice(i,i+100);
   const r=await fetch(base.dataset.endpoint,{method:"POST",body:new URLSearchParams({_csrf_token:base.dataset.token,changes:JSON.stringify(Object.fromEntries(batch.map(k=>[k,changes[k]])))})});
   if(r.status===409)throw Error("配方已被其他人修改，請另開頁面核對。");
   if(!r.ok||r.redirected||(await r.json()).saved!==batch.length)throw Error("儲存未完成，請保留本頁並確認登入。");
   batch.forEach(k=>delete changes[k])
  }
  location.reload()
 }catch(e){sync();status.textContent=e.message;document.querySelectorAll(".me-row").forEach(e=>e.inert=false)}
}
})();
