(() => {
  const $ = id => document.getElementById(id);
  const DB_KEY = "b66_app_v2";
  const empty = () => ({catalog:[], sources:{stocks:[],report:[],additional:[],sales:[]}, active:{stocks:null,report:null,additional:null,sales:null}});
  let db;
  try { db = JSON.parse(localStorage.getItem(DB_KEY)) || empty(); } catch { db = empty(); }
  db.catalog ||= []; db.sources ||= {}; db.active ||= {};
  ["stocks","report","additional","sales"].forEach(k => { db.sources[k] ||= []; });
  const save = () => { try { localStorage.setItem(DB_KEY, JSON.stringify(db)); } catch(e) { alert("Не вдалося зберегти дані. Можливо, сховище браузера переповнене."); } };
  const today = new Date().toISOString().slice(0,10);
  $("globalDate").value = today; $("salesDate").value = today; $("todayLabel").textContent = new Date().toLocaleDateString("uk-UA",{day:"numeric",month:"long",year:"numeric"});
  const fmt = n => Number(n||0).toLocaleString("uk-UA",{maximumFractionDigits:2});
  const esc = s => String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  function showView(name){ document.querySelectorAll(".view").forEach(x=>x.classList.toggle("active",x.id==="view-"+name)); document.querySelectorAll(".tab").forEach(x=>x.classList.toggle("active",x.dataset.view===name)); if(name==="sales") renderSales(); }
  document.querySelectorAll(".tab").forEach(b=>b.addEventListener("click",()=>showView(b.dataset.view)));
  document.querySelectorAll("[data-jump]").forEach(b=>b.addEventListener("click",()=>showView(b.dataset.jump)));
  $("globalDate").addEventListener("change",()=>{$("salesDate").value=$("globalDate").value;renderSales();});
  $("salesDate").addEventListener("change",()=>{$("globalDate").value=$("salesDate").value;renderSales();});

  const sourceNames={stocks:"Залишки",report:"Звіт",additional:"Доприход",sales:"Звіт продажів"};
  ["stocks","report","additional"].forEach(k=>{
    $("upload"+cap(k)).addEventListener("click",()=>$("file"+cap(k)).click());
    $("file"+cap(k)).addEventListener("change",e=>importFile(e.target.files[0],k));
    $(k+"Search").addEventListener("input",()=>renderSource(k));
  });
  function cap(s){return s[0].toUpperCase()+s.slice(1);}
  $("salesFile").addEventListener("change",e=>importFile(e.target.files[0],"sales"));
  async function importFile(file,kind){
    if(!file)return;
    try{
      const rows=await readRows(file);
      if(!rows.length)throw new Error("У файлі не знайдено рядків із даними.");
      const date=(kind==="sales" ? $("salesDate").value : today);
      const entry={id:crypto.randomUUID?crypto.randomUUID():String(Date.now()),name:file.name,date,uploadedAt:new Date().toISOString(),rows};
      db.sources[kind].unshift(entry); db.active[kind]=entry.id; save();
      if(kind==="sales") renderSales(); else renderSource(kind);
      renderDashboard();
    }catch(err){alert("Не вдалося прочитати файл: "+err.message);}
    finally{ if(kind==="sales")$("salesFile").value=""; else $("file"+cap(kind)).value=""; }
  }
  function readRows(file){
    return new Promise((resolve,reject)=>{
      if(!window.XLSX){reject(new Error("Не завантажилася бібліотека Excel. Перевір підключення до інтернету."));return;}
      const reader=new FileReader();
      reader.onerror=()=>reject(new Error("Помилка читання файлу."));
      reader.onload=e=>{try{
        const wb=XLSX.read(e.target.result,{type:"array",cellDates:true});
        const all=[];
        wb.SheetNames.forEach(sheetName=>{
          const sheet=wb.Sheets[sheetName], data=XLSX.utils.sheet_to_json(sheet,{header:1,defval:""});
          const headerIndex=findHeader(data);
          if(headerIndex<0)return;
          const headers=data[headerIndex].map(v=>norm(v));
          data.slice(headerIndex+1).forEach(r=>{
            if(!r.some(v=>String(v).trim()))return;
            const obj={_sheet:sheetName};
            headers.forEach((h,i)=>{if(h)obj[h]=r[i]??"";});
            all.push(obj);
          });
        });
        resolve(all);
      }catch(err){reject(err);}};
      reader.readAsArrayBuffer(file);
    });
  }
  function norm(v){return String(v??"").trim().toLowerCase().replace(/\s+/g," ").replace(/[ё]/g,"е");}
  function findHeader(rows){
    const keys=["товар","номенклатура","название","продукт","наименование","маршрут","route","тт","торговая точка","asm"];
    for(let i=0;i<Math.min(rows.length,15);i++){const line=rows[i].map(norm);if(line.filter(x=>keys.some(k=>x.includes(k))).length>=1)return i;}
    return rows.length?0:-1;
  }
  function activeEntry(k){return db.sources[k].find(x=>x.id===db.active[k])||db.sources[k][0]||null;}
  function field(row,patterns){const keys=Object.keys(row);for(const p of patterns){const k=keys.find(x=>x.includes(p));if(k && String(row[k]).trim()!=="")return row[k];}return "";}
  function number(v){if(typeof v==="number")return v;const s=String(v??"").replace(/\s/g,"").replace(",",".").replace(/[^\d.-]/g,"");return Number(s)||0;}
  function productFromRow(r){
    return {name:String(field(r,["товар","номенклатура","наименование","название","продукт"])||"Без назви").trim(),volume:String(field(r,["обʼєм","объем","ємність","размер","объемность"])||""),qty:number(field(r,["кількість","количество","залишок","остаток","qty","шт","уп"]))};
  }
  function renderSource(k){
    const entry=activeEntry(k), grid=$(k+"Grid"), meta=$(k+"Meta");
    if(!entry){meta.textContent="Файл ще не завантажено";grid.className="product-grid empty-state";grid.textContent=`Завантаж файл «${sourceNames[k]}», щоб побачити товари.`;renderHistory(k);return;}
    meta.textContent=`${entry.name} · ${new Date(entry.uploadedAt).toLocaleString("uk-UA")}`;
    const q=norm($(k+"Search").value||"");
    const items=entry.rows.map(productFromRow).filter(p=>p.name!=="Без назви"||p.qty!==0).filter(p=>norm(p.name+" "+p.volume).includes(q));
    grid.className="product-grid";
    grid.innerHTML=items.length?items.map(p=>{
      const state=p.qty<=0?"stock-zero":p.qty<=5?"stock-low":"stock-good";
      return `<article class="product-card ${state}"><h4>${esc(p.name)}</h4><div class="volume">${esc(p.volume)}</div><div class="quantity">${fmt(p.qty)} <small>од.</small></div></article>`;
    }).join(""):`<div class="empty-state">За цим пошуком товарів не знайдено.</div>`;
    renderHistory(k);
  }
  function renderHistory(k){
    const el=$(k+"History");el.innerHTML=db.sources[k].length?db.sources[k].map(e=>`<div class="history-item"><span><b>${esc(e.name)}</b> · ${esc(e.date)} · ${e.rows.length} рядків</span><span><button data-activate="${e.id}">Відкрити</button> <button data-delete="${e.id}">Видалити</button></span></div>`).join(""):"<p class='muted'>Історія поки порожня.</p>";
    el.querySelectorAll("[data-activate]").forEach(b=>b.onclick=()=>{db.active[k]=b.dataset.activate;save();renderSource(k);});
    el.querySelectorAll("[data-delete]").forEach(b=>b.onclick=()=>{if(confirm("Видалити цей файл та його збережені дані?")){db.sources[k]=db.sources[k].filter(x=>x.id!==b.dataset.delete);if(db.active[k]===b.dataset.delete)db.active[k]=db.sources[k][0]?.id||null;save();renderSource(k);renderDashboard();}});
  }

  function routeRows(entry){
    if(!entry)return [];
    const rows=entry.rows.filter(r=>{const asm=String(field(r,["asm","команда","група"])).trim().toUpperCase();return !asm||asm==="Б66"||asm==="B66";});
    const grouped=new Map();
    rows.forEach(r=>{
      const route=String(field(r,["маршрут","route","код маршрута","номер маршрута"])||"Без маршруту").trim();
      const tt=String(field(r,["торговая точка","торгова точка","название тт","клиент","клиент"] )||"ТТ без назви").trim();
      const product=String(field(r,["товар","номенклатура","наименование","продукт"])||"").trim();
      const amount=number(field(r,["сумма","сума","продажи","продаж","amount"]));
      const packs=number(field(r,["уп","упаковки","количество уп","кількість уп","количество","qty"]));
      if(!grouped.has(route))grouped.set(route,{route,tt:new Map(),amount:0,packs:0});
      const g=grouped.get(route);g.amount+=amount;g.packs+=packs;
      if(!g.tt.has(tt))g.tt.set(tt,{name:tt,amount:0,packs:0,products:[]});
      const t=g.tt.get(tt);t.amount+=amount;t.packs+=packs;if(product)t.products.push({name:product,packs});
    });
    return [...grouped.values()].map(g=>({...g,tt:[...g.tt.values()]})).sort((a,b)=>a.route.localeCompare(b.route,"uk",{numeric:true}));
  }
  function renderSales(){
    const entry=activeEntry("sales"),date=$("salesDate").value;
    $("salesMeta").textContent=entry?`${entry.name} · завантажено ${new Date(entry.uploadedAt).toLocaleDateString("uk-UA")}`:"Звіт не завантажено";
    const routes=routeRows(entry);
    $("salesSummary").innerHTML=`<article class="stat-card"><span>Сума продажів</span><strong>${fmt(routes.reduce((s,r)=>s+r.amount,0))}</strong><small>За завантаженим звітом</small></article><article class="stat-card"><span>Упаковки</span><strong>${fmt(routes.reduce((s,r)=>s+r.packs,0))}</strong><small>За завантаженим звітом</small></article><article class="stat-card"><span>Торгові точки</span><strong>${routes.reduce((s,r)=>s+r.tt.length,0)}</strong><small>Усі ТТ, що є у звіті</small></article>`;
    $("routeCount").textContent=`${routes.length} маршрут(ів)`;
    $("routesGrid").className=routes.length?"route-grid":"route-grid empty-state";
    $("routesGrid").innerHTML=routes.length?routes.map((r,i)=>`<button class="route-card ${selectedRoute===r.route?"selected":""}" data-route="${esc(r.route)}"><b>Маршрут ${esc(r.route)}</b><span>${fmt(r.amount)} · ${fmt(r.packs)} уп. · ${r.tt.length} ТТ</span></button>`).join(""):`Немає маршрутів для цієї дати. Завантаж звіт продажів або перевір структуру колонок.`;
    $("routesGrid").querySelectorAll("[data-route]").forEach(b=>b.onclick=()=>{selectedRoute=b.dataset.route;renderSales();});
    const chosen=routes.find(r=>r.route===selectedRoute);
    if(chosen){$("routeDetails").classList.remove("hidden");$("routeDetails").innerHTML=`<div class="section-head"><div><h3>Маршрут ${esc(chosen.route)}</h3><p class="muted">${fmt(chosen.amount)} · ${fmt(chosen.packs)} упаковок · ${chosen.tt.length} ТТ</p></div></div>`+chosen.tt.map(t=>`<details><summary><b>${esc(t.name)}</b> <span class="muted"> · ${fmt(t.amount)} · ${fmt(t.packs)} уп.</span></summary><table class="detail-table"><thead><tr><th>Товар</th><th>Упаковки</th></tr></thead><tbody>${t.products.map(p=>`<tr><td>${esc(p.name)}</td><td>${fmt(p.packs)}</td></tr>`).join("")||"<tr><td colspan='2'>Деталей товарів у рядках не знайдено</td></tr>"}</tbody></table></details>`).join("");}
    else {$("routeDetails").classList.add("hidden");}
    renderHistory("sales");
  }
  let selectedRoute=null;
  $("salesHistory").addEventListener("click",e=>{
    const b=e.target.closest("button");if(!b)return;
    if(b.dataset.activate){db.active.sales=b.dataset.activate;selectedRoute=null;save();renderSales();}
    if(b.dataset.delete&&confirm("Видалити цей звіт продажів?")){db.sources.sales=db.sources.sales.filter(x=>x.id!==b.dataset.delete);if(db.active.sales===b.dataset.delete)db.active.sales=db.sources.sales[0]?.id||null;selectedRoute=null;save();renderSales();renderDashboard();}
  });

  function renderCatalog(){
    const q=norm($("catalogSearch").value||"");
    const items=db.catalog.filter(p=>norm(p.name+" "+p.volume+" "+p.category).includes(q));
    $("catalogCount").textContent=`${items.length} товарів`;
    $("catalogGrid").innerHTML=items.length?items.map(p=>`<article class="product-card"><h4>${esc(p.name)}</h4><div class="volume">${esc(p.volume)} · ${esc(p.category)}</div><div class="card-actions"><button data-edit="${p.id}">Редагувати</button><button data-remove="${p.id}">Видалити</button></div></article>`).join(""):"<div class='empty-state'>Каталог порожній. Додай перші картки товарів.</div>";
    $("catalogGrid").querySelectorAll("[data-edit]").forEach(b=>b.onclick=()=>openProduct(b.dataset.edit));
    $("catalogGrid").querySelectorAll("[data-remove]").forEach(b=>b.onclick=()=>{if(confirm("Видалити товар із каталогу?")){db.catalog=db.catalog.filter(p=>p.id!==b.dataset.remove);save();renderCatalog();renderDashboard();}});
  }
  $("catalogSearch").addEventListener("input",renderCatalog);
  $("addProduct").onclick=()=>openProduct();
  function openProduct(id){const p=db.catalog.find(x=>x.id===id);$("productId").value=p?.id||"";$("productName").value=p?.name||"";$("productVolume").value=p?.volume||"";$("productCategory").value=p?.category||"";$("dialogTitle").textContent=p?"Редагувати товар":"Новий товар";$("productDialog").showModal();}
  $("productForm").addEventListener("submit",e=>{
    if(e.submitter?.value==="cancel")return;
    e.preventDefault();
    const id=$("productId").value||String(Date.now()),p={id,name:$("productName").value.trim(),volume:$("productVolume").value.trim(),category:$("productCategory").value.trim()||"Інше"};
    if(!p.name)return;
    const i=db.catalog.findIndex(x=>x.id===id);if(i>=0)db.catalog[i]=p;else db.catalog.push(p);
    save();$("productDialog").close();renderCatalog();renderDashboard();
  });
  function renderDashboard(){
    $("statProducts").textContent=db.catalog.length;
    const st=activeEntry("stocks");$("statStock").textContent=st?st.rows.length:"—";
    const sales=activeEntry("sales");const rs=routeRows(sales);$("statSales").textContent=sales?fmt(rs.reduce((s,r)=>s+r.amount,0)):"—";$("statRoutes").textContent=rs.length;
  }
  ["stocks","report","additional"].forEach(renderSource);renderCatalog();renderSales();renderDashboard();
})();