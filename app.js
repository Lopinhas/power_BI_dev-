"use strict";
(() => {
  const $ = id => document.getElementById(id);
  const STORAGE_KEY = "controleRecebimentoBI.v2";
  const state = { sheets:{}, current:"", rows:[], filtered:[], editing:null, charts:{}, fileName:"", chartRequested:false };
  const money = n => Number(n||0).toLocaleString("pt-BR",{style:"currency",currency:"BRL"});
  const norm = v => String(v??"").trim().replace(/\s+/g," ").toUpperCase();
  const esc = v => String(v??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  function status(msg,error=false){$("statusText").textContent=msg;$("statusText").style.color=error?"#fca5a5":"";}
  function num(v){
    if(typeof v==="number") return Number.isFinite(v)?v:0;
    let s=String(v??"").trim().replace(/\s/g,"").replace(/[R$]/gi,"");
    if(!s)return 0;
    if(s.includes(",")&&s.includes("."))s=s.replace(/\./g,"").replace(",",".");
    else if(s.includes(","))s=s.replace(",",".");
    const n=Number(s.replace(/[^\d.-]/g,""));return Number.isFinite(n)?n:0;
  }
  function findKey(row,candidates){
    const keys=Object.keys(row||{});
    for(const c of candidates){const k=keys.find(x=>norm(x)===norm(c));if(k)return k;}
    return null;
  }
  function dateInfo(row){
    const key=findKey(row,["Data Entrada","DT_REC","DATA DO RECEBIMENTO","DATA EMISSÃO","DATA EMISSAO","DATA","DT_ENTRADA"])||Object.keys(row).find(k=>/DATA|DT[_ ]/i.test(k));
    const v=key?row[key]:"";
    if(v instanceof Date&&!isNaN(v))return {year:String(v.getFullYear()),ym:`${v.getFullYear()}-${String(v.getMonth()+1).padStart(2,"0")}`};
    if(typeof v==="number"&&window.XLSX?.SSF){const d=XLSX.SSF.parse_date_code(v);if(d?.y&&d?.m)return {year:String(d.y),ym:`${d.y}-${String(d.m).padStart(2,"0")}`};}
    const s=String(v??"").trim();let m=s.match(/^(\d{4})[-/](\d{1,2})/);
    if(m)return {year:m[1],ym:`${m[1]}-${m[2].padStart(2,"0")}`};
    m=s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
    if(m)return {year:m[3],ym:`${m[3]}-${m[2].padStart(2,"0")}`};
    return {year:"SEM_DATA",ym:"SEM_DATA"};
  }
  function alertText(r){return [r._manualDiv?(r._manualObs?`${r._manualDiv} (${r._manualObs})`:r._manualDiv):"",r._autoAlerts||""].filter(Boolean).join(" | ");}
  function prepareRows(sheet,raw){
    return raw.map((source,i)=>{
      const row={};Object.keys(source).forEach(k=>row[String(k).trim()]=source[k] instanceof Date?source[k].toLocaleDateString("pt-BR"):source[k]);
      const d=dateInfo(source),alerts=[];
      const unit=findKey(row,["Vlr_Unt","VL UNIT","VALOR UNITÁRIO","VALOR UNITARIO"]);
      const qty=findKey(row,["Qty_Recebido","QTY_RECEBIDO","QUANTIDADE","QTD"]);
      const total=findKey(row,["Vlr_Total","VLR_TOTAL","VL C/ IPI","VALOR TOTAL","TOTAL"]);
      if(unit&&qty&&total&&num(row[unit])>0&&num(row[qty])>0&&Math.abs(num(row[unit])*num(row[qty])-num(row[total]))>.05)alerts.push("Diferença no cálculo do total");
      if(norm(sheet)==="DIV"&&!norm(row.PRODUTO||row.Produto))alerts.push("Produto não informado");
      return {...row,_id:`${sheet}_${i}`,_year:d.year,_ym:d.ym,_autoAlerts:alerts.join(" | "),_manualDiv:"",_manualObs:""};
    });
  }
  function persist(){
    try{
      const payload={version:2,savedAt:new Date().toISOString(),fileName:state.fileName,current:state.current,sheets:state.sheets};
      localStorage.setItem(STORAGE_KEY,JSON.stringify(payload));
      $("storageText").textContent=`Salvo automaticamente neste navegador • ${new Date().toLocaleTimeString("pt-BR")}`;
      $("backupBtn").disabled=false;
    }catch(err){$("storageText").textContent="Não foi possível salvar: armazenamento cheio ou indisponível.";console.error(err);}
  }
  function restoreState(data){
    if(!data||!data.sheets||!Object.keys(data.sheets).length)throw new Error("Backup sem planilhas válidas.");
    state.sheets=data.sheets;state.fileName=data.fileName||"Backup restaurado";
    const names=Object.keys(state.sheets);state.current=names.includes(data.current)?data.current:names[0];
    enableControls();fillSheetOptions();$("sheetSelect").value=state.current;fillDates();render();
    status(`Dados recuperados: ${names.length} abas disponíveis.`);
    $("storageText").textContent="Dados recuperados do armazenamento local.";
    persist();
  }
  function enableControls(){
    ["sheetSelect","yearFilter","monthFilter","searchInput","alertsOnly","exportBtn","resetBtn","backupBtn"].forEach(id=>$(id).disabled=false);
  }
  function fillSheetOptions(){
    $("sheetSelect").innerHTML=Object.entries(state.sheets).map(([n,rows])=>`<option value="${esc(n)}">${esc(n)} (${rows.length})</option>`).join("");
    $("kpiSheets").textContent=Object.keys(state.sheets).length;
  }
  function handleFile(file){
    if(!file)return;
    const ext=file.name.split(".").pop().toLowerCase();
    if(!["xlsx","xls","xlsm","csv"].includes(ext)){status("Formato inválido. Use XLSX, XLS, XLSM ou CSV.",true);return;}
    if(!window.XLSX){status("A biblioteca Excel não carregou. Confira a internet e recarregue a página.",true);return;}
    status(`Lendo ${file.name}...`);
    const reader=new FileReader();
    reader.onerror=()=>status("O navegador não conseguiu ler o arquivo.",true);
    reader.onload=e=>{
      try{
        const wb=XLSX.read(new Uint8Array(e.target.result),{type:"array",cellDates:true});
        if(!wb.SheetNames.length)throw new Error("Não encontrei abas na planilha.");
        const next={};
        wb.SheetNames.forEach(name=>{const raw=XLSX.utils.sheet_to_json(wb.Sheets[name],{defval:"",raw:true,blankrows:false});next[name]=prepareRows(name,raw);});
        state.sheets=next;state.fileName=file.name;
        state.current=wb.SheetNames.find(n=>norm(n)==="EBF")||wb.SheetNames[0];
        $("searchInput").value="";$("alertsOnly").checked=false;
        enableControls();fillSheetOptions();$("sheetSelect").value=state.current;fillDates();render();persist();
        const count=Object.values(state.sheets).reduce((a,b)=>a+b.length,0);
        status(`${file.name}: ${wb.SheetNames.length} abas e ${count.toLocaleString("pt-BR")} registros carregados.`);
      }catch(err){console.error(err);status(`Erro ao importar: ${err.message||"arquivo inválido."}`,true);}
    };
    reader.readAsArrayBuffer(file);
  }
  function monthLabel(ym){
    if(ym==="SEM_DATA")return "Sem data";const [y,m]=ym.split("-");
    return `${["Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"][Number(m)-1]||m}/${y}`;
  }
  function fillDates(){
    const rows=state.sheets[state.current]||[],years=[...new Set(rows.map(r=>r._year))].sort();
    $("yearFilter").innerHTML='<option value="ALL">Todos os anos</option>'+years.map(y=>`<option value="${esc(y)}">${y==="SEM_DATA"?"Sem data":y}</option>`).join("");
    fillMonths();
  }
  function fillMonths(){
    const year=$("yearFilter").value||"ALL",rows=(state.sheets[state.current]||[]).filter(r=>year==="ALL"||r._year===year);
    const months=[...new Set(rows.map(r=>r._ym))].sort();
    $("monthFilter").innerHTML='<option value="ALL">Todos os meses</option>'+months.map(m=>`<option value="${esc(m)}">${monthLabel(m)}</option>`).join("");
  }
  function getTotalKey(rows){
    const sample=rows[0]||{};return findKey(sample,["Vlr_Total","VLR_TOTAL","VL C/ IPI","VALOR TOTAL","TOTAL"]);
  }
  function render(){
    const all=state.sheets[state.current]||[],year=$("yearFilter").value||"ALL",month=$("monthFilter").value||"ALL",q=$("searchInput").value.trim().toLowerCase(),only=$("alertsOnly").checked;
    const rows=all.filter(r=>{
      if(year!=="ALL"&&r._year!==year)return false;if(month!=="ALL"&&r._ym!==month)return false;
      const a=alertText(r);if(only&&!a)return false;
      if(q&&!Object.entries(r).some(([k,v])=>!k.startsWith("_")&&String(v??"").toLowerCase().includes(q))&&!a.toLowerCase().includes(q))return false;
      return true;
    });
    state.rows=all;state.filtered=rows;
    const totalKey=getTotalKey(all),sum=totalKey?rows.reduce((s,r)=>s+num(r[totalKey]),0):0;
    $("kpiRows").textContent=rows.length.toLocaleString("pt-BR");$("kpiTotal").textContent=money(sum);
    $("kpiAlerts").textContent=rows.filter(r=>!!alertText(r)).length.toLocaleString("pt-BR");
    $("tableNote").textContent=`${rows.length.toLocaleString("pt-BR")} registros${rows.length>500?" — exibindo os primeiros 500":""}`;
    renderSheetCharts();
    drawTable(rows);
  }

  const CHART_COLORS=["#38bdf8","#34d399","#fbbf24","#a78bfa","#fb7185","#2dd4bf","#f97316","#818cf8","#e879f9","#94a3b8"];
  function divergenceTypes(row){
    const found=[];
    const add=value=>{
      const label=String(value??"").trim();
      if(!label)return;
      label.split(/\s*[;|]\s*/).forEach(part=>{
        const clean=part.trim();
        if(clean&&!found.some(x=>norm(x)===norm(clean)))found.push(clean);
      });
    };
    if(row._manualDiv)add(row._manualDiv);
    // Read explicit classification columns from the imported worksheet.
    Object.keys(row).forEach(key=>{
      if(key.startsWith("_"))return;
      if(/TIPO.*DIVERG|DIVERG.NCIA|MOTIVO.*DIVERG|CLASSIFICA.*DIVERG|OCORR.NCIA/i.test(key))add(row[key]);
    });
    // Keep automatic checks as their own identifiable categories.
    if(row._autoAlerts)add(row._autoAlerts);
    return found;
  }
  function buildSheetChartData(rows){
    const monthMap={};
    rows.forEach(row=>{
      const month=row._ym||"SEM_DATA";
      if(!monthMap[month])monthMap[month]={};
      divergenceTypes(row).forEach(type=>{
        const key=norm(type);
        if(!monthMap[month][key])monthMap[month][key]={label:type,count:0};
        monthMap[month][key].count++;
      });
    });
    const months=Object.keys(monthMap).sort();
    const types=[...new Set(months.flatMap(m=>Object.keys(monthMap[m])))];
    const totals=months.map(m=>Object.values(monthMap[m]).reduce((sum,item)=>sum+item.count,0));
    const datasets=types.map((type,index)=>({
      label:months.map(m=>monthMap[m][type]?.label).find(Boolean)||type,
      data:months.map((m,i)=>{
        const count=monthMap[m][type]?.count||0;
        return totals[i]?(count/totals[i])*100:0;
      }),
      counts:months.map(m=>monthMap[m][type]?.count||0),
      totals:[...totals],
      backgroundColor:CHART_COLORS[index%CHART_COLORS.length],
      borderColor:CHART_COLORS[index%CHART_COLORS.length],
      pointBackgroundColor:CHART_COLORS[index%CHART_COLORS.length],
      borderWidth:2,pointRadius:3,pointHoverRadius:6,tension:.32
    }));
    return {months,types,datasets,totals};
  }
  function drawSheetChart(canvas,rows,style){
    if(!window.Chart||!canvas)return;
    const data=buildSheetChartData(rows);
    const old=state.charts[canvas.id];if(old)old.destroy();
    if(!data.datasets.length){
      const parent=canvas.parentElement;
      parent.innerHTML='<div class="empty chart-empty">Nenhuma divergência classificada nesta aba. Registre uma divergência na tabela ou confira se a planilha possui uma coluna de tipo de divergência.</div>';
      return;
    }
    const stacked=style==="bar"||style==="area";
    const chartType=style==="bar"?"bar":"line";
    const datasets=data.datasets.map(ds=>({
      ...ds,
      fill:style==="area"?"origin":false,
      stack:stacked?"divergencias":undefined
    }));
    try{
      state.charts[canvas.id]=new Chart(canvas,{
        type:chartType,
        data:{labels:data.months.map(monthLabel),datasets},
        options:{
          responsive:true,maintainAspectRatio:false,
          interaction:{mode:"index",intersect:false},
          plugins:{
            legend:{display:true,position:"bottom",labels:{color:"#d8e6f7",usePointStyle:true,pointStyle:"circle",padding:15,boxWidth:8}},
            tooltip:{callbacks:{
              label:ctx=>{
                const ds=ctx.dataset,index=ctx.dataIndex;
                const pct=Number(ds.data[index]||0).toLocaleString("pt-BR",{maximumFractionDigits:1});
                return `${ds.label}: ${pct}% (${ds.counts[index]} de ${ds.totals[index]} ocorrências)`;
              },
              footer:items=>{
                const point=items[0];return point?`Total no mês: ${point.dataset.totals[point.dataIndex]} ocorrências`:"";
              }
            }}
          },
          scales:{
            x:{stacked:stacked,ticks:{color:"#a9bad0"},grid:{color:"#26364d"}},
            y:{stacked:stacked,beginAtZero:true,max:100,ticks:{color:"#a9bad0",callback:v=>`${v}%`},grid:{color:"#26364d"},title:{display:true,text:"Participação no total de divergências do mês",color:"#a9bad0"}}
          }
        }
      });
    }catch(error){
      console.error("Falha ao montar gráfico da aba",canvas.id,error);
      canvas.parentElement.innerHTML='<div class="empty chart-empty">Não foi possível desenhar este gráfico. Recarregue a página e tente novamente.</div>';
    }
  }
  function renderSheetCharts(){
    const host=$("sheetCharts");if(!host)return;
    Object.values(state.charts).forEach(chart=>chart?.destroy());
    state.charts={};
    const names=Object.keys(state.sheets);
    if(!names.length){
      host.innerHTML='<div class="card empty">Importe uma planilha para visualizar a análise de divergências.</div>';
      return;
    }
    // O gráfico só é exibido depois que o usuário escolhe explicitamente uma aba.
    if(!state.chartRequested){
      host.innerHTML='<div class="card empty chart-empty">Escolha uma aba no campo “Aba” acima para visualizar o gráfico de divergências correspondente.</div>';
      return;
    }
    if(!window.Chart){
      host.innerHTML='<div class="card empty">A biblioteca de gráficos não carregou. Verifique a conexão com a internet e atualize a página.</div>';
      return;
    }
    const name=state.current;
    const rows=state.sheets[name]||[];
    const total=rows.reduce((sum,row)=>sum+divergenceTypes(row).length,0);
    host.innerHTML=`<article class="card chart-card sheet-chart-card">
      <div class="card-title"><div><span class="sheet-chip">ABA SELECIONADA</span><h3>${esc(name)}</h3><p>${rows.length.toLocaleString("pt-BR")} registros · ${total.toLocaleString("pt-BR")} ocorrências de divergência identificadas</p></div>
      <span class="chart-summary">${total?`${new Set(rows.flatMap(divergenceTypes).map(norm)).size} tipos identificados`:"Sem divergências identificadas"}</span></div>
      <div class="chart-area"><canvas id="selectedSheetChart"></canvas></div>
      <p class="chart-footnote">Cada mês soma 100% quando há divergências. A porcentagem representa a participação daquele tipo entre todas as ocorrências do mês.</p>
    </article>`;
    drawSheetChart($("selectedSheetChart"),rows,$("globalChartStyle")?.value||"line");
  }

  function aggregate(rows,mode,totalKey){
    const map={};rows.forEach(r=>{
      let key;
      if(mode==="month")key=r._ym||"SEM_DATA";
      else if(mode==="supplier"){const k=findKey(r,["Fornecedor","FORNECEDOR","EMPRESA","RAZÃO SOCIAL"]);key=norm(k?r[k]:"")||"NÃO INFORMADO";}
      else{const k=findKey(r,["Status","Conferido Por","VISTO CONFERÊNCIA","TIPO DE DIVERGÊNCIA","UN_Medida","UN"]);key=norm(r._manualDiv||(k?r[k]:""))||"SEM CATEGORIA";}
      map[key]=(map[key]||0)+(mode==="category"?1:(totalKey?num(r[totalKey]):1));
    });
    return Object.entries(map).sort((a,b)=>b[1]-a[1]).slice(0,mode==="supplier"?10:14);
  }
  function drawChart(key,canvas,mode,rows,totalKey){
    if(!window.Chart||!canvas)return;if(state.charts[key])state.charts[key].destroy();
    const entries=aggregate(rows,mode,totalKey),isMonth=mode==="month",isDoughnut=mode==="category";
    state.charts[key]=new Chart(canvas,{type:isDoughnut?"doughnut":isMonth?"line":"bar",data:{labels:entries.map(x=>isMonth?monthLabel(x[0]):x[0]),datasets:[{label:totalKey&&mode!=="category"?"Valor (R$)":"Registros",data:entries.map(x=>x[1]),backgroundColor:isDoughnut?["#38bdf8","#34d399","#fbbf24","#818cf8","#f472b6","#2dd4bf","#fb7185","#94a3b8"]:"#38bdf8",borderColor:"#38bdf8",borderWidth:isDoughnut?1:2,tension:.3,fill:false,borderRadius:mode==="supplier"?5:0}]},options:{responsive:true,maintainAspectRatio:false,indexAxis:mode==="supplier"?"y":"x",plugins:{legend:{display:isDoughnut,labels:{color:"#dbeafe"}},tooltip:{callbacks:{label:c=>totalKey&&mode!=="category"?money(c.raw):`${c.raw} registros`}}},scales:isDoughnut?{}:{x:{ticks:{color:"#a9bad0"},grid:{color:"#26364d"}},y:{beginAtZero:true,ticks:{color:"#a9bad0"},grid:{color:"#26364d"}}}}});
  }
  function drawTable(rows){
    const box=$("tableContainer");if(!rows.length){box.innerHTML='<div class="empty">Nenhum registro encontrado para esses filtros.</div>';return;}
    const visible=rows.slice(0,500),headers=Object.keys(visible[0]).filter(k=>!k.startsWith("_"));
    let html="<table><thead><tr><th>Alerta / Ação</th>"+headers.map(h=>`<th>${esc(h)}</th>`).join("")+"</tr></thead><tbody>";
    visible.forEach(r=>{const alert=alertText(r);html+=`<tr class="${alert?"alert-row":""}"><td>${alert?`<span class="alert-tag">${esc(alert)}</span><br>`:""}<button class="row-btn" data-id="${esc(r._id)}">${r._manualDiv?"Editar":"＋ Divergência"}</button></td>${headers.map(h=>`<td>${esc(r[h])}</td>`).join("")}</tr>`;});
    box.innerHTML=html;box.querySelectorAll("[data-id]").forEach(b=>b.addEventListener("click",()=>openModal(b.dataset.id)));
  }
  function openModal(id){
    const row=state.rows.find(r=>r._id===id);if(!row)return;state.editing=id;
    const keys=[findKey(row,["NF","N° Nota Fiscal","NOTA FISCAL"]),findKey(row,["Código","CÓDIGO","Cód EBF"]),findKey(row,["Fornecedor","FORNECEDOR"])];
    $("modalContext").textContent=keys.map(k=>k?row[k]:"").filter(Boolean).join(" • ")||`Aba: ${state.current}`;
    const presets=[...$("divType").options].map(o=>o.value);
    if(row._manualDiv&&presets.includes(row._manualDiv)){$("divType").value=row._manualDiv;$("customType").value="";}
    else if(row._manualDiv){$("divType").value="OUTRA";$("customType").value=row._manualDiv;}
    else{$("divType").value="MARGEM DE PREÇO";$("customType").value="";}
    $("customWrap").classList.toggle("hidden",$("divType").value!=="OUTRA");$("observation").value=row._manualObs||"";$("modal").classList.remove("hidden");
  }
  function closeModal(){$("modal").classList.add("hidden");state.editing=null;}
  function saveManual(type,obs){
    const row=state.rows.find(r=>r._id===state.editing);if(!row)return;
    row._manualDiv=type;row._manualObs=obs;closeModal();persist();render();status("Divergência salva automaticamente neste navegador.");
  }
  function exportCsv(){
    const rows=state.filtered;if(!rows.length){status("Não há registros para exportar.",true);return;}
    const headers=Object.keys(rows[0]).filter(k=>!k.startsWith("_")),all=[...headers,"DIVERGÊNCIA MANUAL","OBSERVAÇÃO","ALERTAS AUTOMÁTICOS"];
    const cell=v=>'"'+String(v??"").replace(/"/g,'""')+'"';
    const csv=[all.map(cell).join(";"),...rows.map(r=>[...headers.map(h=>r[h]),r._manualDiv,r._manualObs,r._autoAlerts].map(cell).join(";"))].join("\r\n");
    download("\uFEFF"+csv,`recebimento_${state.current||"dados"}.csv`,"text/csv;charset=utf-8");status("CSV exportado.");
  }
  function download(content,name,type){
    const url=URL.createObjectURL(new Blob([content],{type})),a=document.createElement("a");a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1200);
  }
  function backup(){
    const data={version:2,savedAt:new Date().toISOString(),fileName:state.fileName,current:state.current,sheets:state.sheets};
    download(JSON.stringify(data,null,2),`backup_recebimento_${new Date().toISOString().slice(0,10)}.json`,"application/json");status("Backup JSON criado.");
  }
  $("divType").addEventListener("change",()=>$("customWrap").classList.toggle("hidden",$("divType").value!=="OUTRA"));
  $("divForm").addEventListener("submit",e=>{
    e.preventDefault();let type=$("divType").value;if(type==="OUTRA")type=$("customType").value.trim().toUpperCase();
    if(!type){$("customType").focus();return;}saveManual(type,$("observation").value.trim());
  });
  $("clearDiv").addEventListener("click",()=>{const r=state.rows.find(x=>x._id===state.editing);if(r){r._manualDiv="";r._manualObs="";}closeModal();persist();render();status("Divergência removida.");});
  $("closeModal").addEventListener("click",closeModal);$("modal").addEventListener("click",e=>{if(e.target===$("modal"))closeModal();});
  document.addEventListener("keydown",e=>{if(e.key==="Escape")closeModal();});
  $("fileInput").addEventListener("change",e=>{handleFile(e.target.files[0]);e.target.value="";});
  $("restoreInput").addEventListener("change",e=>{
    const file=e.target.files[0];if(!file)return;const reader=new FileReader();
    reader.onload=()=>{try{restoreState(JSON.parse(reader.result));}catch(err){status(`Falha ao restaurar: ${err.message}`,true);}};
    reader.onerror=()=>status("Não foi possível ler o backup.",true);reader.readAsText(file);e.target.value="";
  });
  $("sheetSelect").addEventListener("change",()=>{state.current=$("sheetSelect").value;state.chartRequested=true;fillDates();render();});
  $("yearFilter").addEventListener("change",()=>{fillMonths();render();});
  ["monthFilter","searchInput","alertsOnly"].forEach(id=>$(id).addEventListener(id==="searchInput"?"input":"change",render));
  $("globalChartStyle").addEventListener("change",renderSheetCharts);
  $("exportBtn").addEventListener("click",exportCsv);$("backupBtn").addEventListener("click",backup);
  $("resetBtn").addEventListener("click",()=>{
    if(!confirm("Isso removerá os dados carregados deste navegador. Faça um backup antes. Continuar?"))return;
    state.sheets={};state.current="";state.rows=[];state.filtered=[];state.fileName="";state.chartRequested=false;
    Object.values(state.charts).forEach(c=>c?.destroy());state.charts={};
    localStorage.removeItem(STORAGE_KEY);
    ["sheetSelect","yearFilter","monthFilter","searchInput","alertsOnly","exportBtn","resetBtn","backupBtn"].forEach(id=>$(id).disabled=true);
    $("sheetSelect").innerHTML='<option value="">Nenhuma</option>';$("yearFilter").innerHTML='<option value="ALL">Todos</option>';$("monthFilter").innerHTML='<option value="ALL">Todos</option>';
    $("kpiSheets").textContent=$("kpiRows").textContent=$("kpiAlerts").textContent="0";$("kpiTotal").textContent=money(0);
    $("tableContainer").innerHTML='<div class="empty">Importe um arquivo .xlsx, .xls ou .csv.</div>';$("tableNote").textContent="Nenhuma planilha carregada.";
    $("storageText").textContent="Nenhum conjunto de dados salvo.";status("Dados removidos deste navegador.");
  });
  try{
    const saved=localStorage.getItem(STORAGE_KEY);
    if(saved){restoreState(JSON.parse(saved));status("Últimos dados recuperados automaticamente.");}
    else{$("storageText").textContent="Aguardando importação da primeira planilha.";}
  }catch(err){console.warn("Não foi possível recuperar os dados salvos.",err);status("Não foi possível recuperar os dados salvos.",true);}
})();
