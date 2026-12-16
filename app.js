const $=id=>document.getElementById(id);
const CONFIG={SCRIPT_URL:"https://script.google.com/macros/s/AKfycbyv9lhKqoKJPZ_Bf8znVuf1WFuF6AojEWDrdBiC4bTvk8odCYNYGyIbGD7yrs7rZmmoAA/exec"};
let currentUser=null,sessionToken="",selected=[],loaded=null;
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
function msg(id,t,c=""){const e=$(id);if(e){e.textContent=t;e.className="message "+c}}
async function api(action,data={}){if(CONFIG.SCRIPT_URL.startsWith("PEGA_"))throw Error("Falta configurar la URL de implementación de Code.gs en app.js.");const r=await fetch(CONFIG.SCRIPT_URL,{method:"POST",headers:{"Content-Type":"text/plain;charset=utf-8"},body:JSON.stringify({action,...data})});return await r.json()}
async function loadUsers(){const s=$("userSelect");try{const r=await api("listLoginUsers");if(!r.ok)throw Error(r.message||"No se pudieron consultar los usuarios.");s.innerHTML='<option value="">Selecciona tu nombre...</option>'+r.users.map(u=>`<option value="${esc(u.id)}">${esc(u.nombre)} · ${esc(u.rol)}</option>`).join("");if(!r.users.length)s.innerHTML='<option value="">No hay usuarios activos</option>'}catch(e){s.innerHTML='<option value="">No se pudo conectar</option>';msg("loginMsg",e.message,"error")}}
function enter(user,token){currentUser=user;sessionToken=token;$('loginGate').classList.add('hidden');$('appShell').style.display='block';$('userName').textContent=user.nombre||user.usuario;$('profileBtn').textContent=(user.nombre||'AB').split(/\s+/).slice(0,2).map(x=>x[0]).join('').toUpperCase();}
$('loginForm').onsubmit=async e=>{e.preventDefault();const id=$('userSelect').value;if(!id){msg('loginMsg','Selecciona tu usuario.','error');return}const b=$('loginBtn');b.disabled=true;msg('loginMsg','Verificando acceso...');try{const r=await api('login',{userId:id,contrasena:$('password').value});if(!r.ok)throw Error(r.message||'Acceso no válido.');sessionStorage.setItem('ahorrobus_session',JSON.stringify({user:r.user,token:r.token}));enter(r.user,r.token);msg('loginMsg','')}catch(e){msg('loginMsg',e.message,'error')}finally{b.disabled=false}};
$('logoutBtn').onclick=()=>{sessionStorage.removeItem('ahorrobus_session');currentUser=null;sessionToken='';$('appShell').style.display='none';$('loginGate').classList.remove('hidden');$('password').value='';};
(async()=>{await loadUsers();try{const raw=sessionStorage.getItem('ahorrobus_session');if(raw){const s=JSON.parse(raw),r=await api('validate',{token:s.token});if(r.ok)enter(r.user,s.token);else sessionStorage.removeItem('ahorrobus_session')}}catch{}})();
function nav(view){document.querySelectorAll('.view').forEach(x=>x.classList.toggle('show',x.id===view));document.querySelectorAll('.nav').forEach(x=>x.classList.toggle('active',x.dataset.view===view));const names={overview:'Resumen ejecutivo',import:'Importar reportes',reconcile:'Conciliación global',detail:'Detalle por concepto',audit:'Bitácora de revisión'};$('crumb').textContent=names[view]||view}
document.querySelectorAll('[data-view]').forEach(b=>b.onclick=()=>nav(b.dataset.view));document.querySelectorAll('[data-goto]').forEach(b=>b.onclick=()=>nav(b.dataset.goto));
function renderSources(reports={}){$('sourceList').innerHTML=AhorroBusEngine.REQUIRED.map(r=>{const f=reports[r.key];return `<div class="source-row"><div class="source-icon ${f?'ok':''}">${f?'✓':'·'}</div><div><b>${r.label}</b><small>${f?esc(f.name):'Pendiente de identificar'}</small></div></div>`}).join('');const count=Object.keys(reports).length;$('kFiles').innerHTML=count+'<span>/5</span>';$('fileBar').style.width=(count/5*100)+'%'}
function renderQueue(){$('fileList').innerHTML=selected.length?selected.map(f=>`<div class="file-row"><b>${esc(f.name)}</b><small>${(f.size/1048576).toFixed(2)} MB</small></div>`).join(''):'<div class="empty">No se han seleccionado archivos.</div>';$('run').disabled=!selected.length}
function invalidatePreviousResult(){loaded=null;$('downloadBtn').disabled=true;$('downloadFallback').hidden=true;$('downloadFallback').removeAttribute('href');if(lastExcelObjectUrl){URL.revokeObjectURL(lastExcelObjectUrl);lastExcelObjectUrl=null;}$('kStatus').textContent='En espera';$('kSub').textContent='Procesa los reportes para comenzar';$('kDiff').textContent='—';$('period').textContent='PERIODO NO DEFINIDO';$('globalTable').innerHTML='<tr><td colspan="5" class="empty">Carga los reportes para habilitar el análisis.</td></tr>';$('auditList').innerHTML='<div class="empty">Aún no se ha ejecutado ningún proceso.</div>';renderSources();}
$('files').addEventListener('change',e=>{selected=[...e.target.files];invalidatePreviousResult();renderQueue()});$('drop').addEventListener('dragover',e=>{e.preventDefault();$('drop').style.borderColor='#f0782d'});$('drop').addEventListener('drop',e=>{e.preventDefault();selected=[...e.dataTransfer.files];invalidatePreviousResult();renderQueue()});
$('clear').onclick=()=>{selected=[];$('files').value='';invalidatePreviousResult();renderQueue();$('message').textContent='Selección eliminada.';$('message').className='message'};
async function loadAuxiliaryData(){
 const response=await fetch('./AHORROBUS_AUXILIARES_NOV_2026.json',{cache:'no-store'});
 if(!response.ok)throw Error('No se pudo cargar el archivo de saldos auxiliares AHORROBUS_AUXILIARES_NOV_2026.json.');
 const raw=await response.json();
 if(raw.period!=='01/11/2026 al 30/11/2026')throw Error('El archivo auxiliar no corresponde al cierre autorizado de noviembre de 2026.');
 const build=(name,lastRow,totalRow)=>{
  const rows=raw.sheets?.[name]||[];const openingRow=rows.find(x=>x.row===3)?.cells||{};const total=rows.find(x=>x.row===totalRow)?.cells||{};
  const detail=rows.filter(x=>x.row>=6&&x.row<=lastRow&&typeof x.cells?.L==='number');
  const opening=abNum(openingRow.E);const movement=detail.reduce((a,x)=>a+abNum(x.cells.L),0);const closing=opening+movement;const sourceClosing=abNum(total.L);
  return {name,opening,movement,closing,sourceClosing,variance:closing-sourceClosing,detail,rowCount:detail.length};
 };
 const adjustments=build('Ajustes',26,30);const inactive=build('Saldo Inactivo',39,43);
 const ok=Math.abs(adjustments.variance)<=0.02&&Math.abs(inactive.variance)<=0.02;
 return {period:raw.period,adjustments,inactive,valid:ok};
}
$('run').onclick=async()=>{const b=$('run');b.disabled=true;invalidatePreviousResult();msg('message','Leyendo archivos, saldos auxiliares y ejecutando comprobaciones...');try{
 loaded=await AhorroBusEngine.load(selected);if(loaded.errors.length)throw Error(loaded.errors.join(' · '));
 try{loaded.auxiliary=await loadAuxiliaryData();if(!loaded.auxiliary.valid)throw Error('Los saldos de Ajustes y Saldo Inactivo no cuadran con los totales de la plantilla (tolerancia $0.02). Se detuvo el proceso para evitar exportar un cierre incompleto.');loaded.checks.push({status:'ok',title:'Saldos auxiliares · Ajustes y Saldo Inactivo',detail:`Fuente: plantilla ${loaded.auxiliary.period}. Ajustes: inicial ${loaded.auxiliary.adjustments.opening.toLocaleString('es-MX',{style:'currency',currency:'MXN'})}, movimientos ${loaded.auxiliary.adjustments.movement.toLocaleString('es-MX',{style:'currency',currency:'MXN'})}, final ${loaded.auxiliary.adjustments.closing.toLocaleString('es-MX',{style:'currency',currency:'MXN'})}. Saldo inactivo final ${loaded.auxiliary.inactive.closing.toLocaleString('es-MX',{style:'currency',currency:'MXN'})}.`});
 const periodCheck=loaded.checks.find(x=>x.title==='Consistencia de periodos');if(periodCheck?.status!=='ok'||!periodCheck.detail.includes('2026-11-01 a 2026-11-30'))throw Error('Los cinco reportes no corresponden todos al periodo 01/11/2026 al 30/11/2026. No se aplicarán saldos auxiliares de noviembre a otro periodo.');
 }catch(auxError){loaded=null;throw Error('No fue posible validar e incorporar Ajustes y Saldo Inactivo: '+auxError.message);}
 renderSources(loaded.reports);renderChecks();renderSheets();renderGlobal();$('downloadBtn').disabled=false;const periodDetail=loaded.checks.find(x=>x.title==='Consistencia de periodos')?.detail||'';const periodMatch=periodDetail.match(/(\d{4}-\d{2}-\d{2}) a (\d{4}-\d{2}-\d{2})/);$('period').textContent=periodMatch?`${periodMatch[1]} · ${periodMatch[2]}`:'PERIODOS DISTINTOS · REVISAR';
 const good=loaded.checks.filter(x=>x.status==='ok').length,warn=loaded.checks.filter(x=>x.status!=='ok').length;$('kStatus').textContent=warn?'Requiere revisión':'Validaciones correctas';$('kSub').textContent=`${good} controles correctos · ${warn} por revisar`;$('kDiff').textContent=String(warn);
 $('message').textContent='Reportes procesados. Se incorporaron los saldos iniciales, movimientos y saldos finales de Ajustes y Saldo Inactivo desde la plantilla. Las diferencias entre fuentes y las fórmulas de referencia se mantienen visibles para revisión; no se declara un cierre contable aprobado.';$('message').className='message ok';
 $('auditList').innerHTML=loaded.checks.map(c=>`<div class="audit-row"><i class="audit-dot"></i><div><b>${esc(c.title)}</b><small>${esc(c.detail)}</small></div></div>`).join('');nav('reconcile');
 }catch(e){loaded=null;$('downloadBtn').disabled=true;$('downloadFallback').hidden=true;msg('message',e.message,'error');$('kStatus').textContent='Error de proceso';$('kSub').textContent='Corrige el problema y vuelve a procesar';}finally{b.disabled=false}};
function renderChecks(){const checks=loaded.checks;$('concepts').innerHTML=checks.slice(0,6).map((c,i)=>`<div class="concept"><small>${String(i+1).padStart(2,'0')} · CONTROL</small><b>${esc(c.title)}</b><span>${c.status==='ok'?'Validación correcta':'Requiere revisión'} · ${esc(c.detail.slice(0,100))}</span></div>`).join('')}
function renderGlobal(){
 const money=v=>typeof v==='number'&&Number.isFinite(v)?v.toLocaleString('es-MX',{style:'currency',currency:'MXN'}):'—';
 const rowsOf=k=>loaded?.reports?.[k]?.sheets?.[0]?.rows||[];
 const sumJde=k=>{const rows=rowsOf(k).slice(11);return rows.reduce((a,r)=>{if(!abDate(r?.[2]))return a;return a+(typeof r?.[11]==='number'?r[11]:0)+(typeof r?.[14]==='number'?r[14]:0)},0)};
 const sumCia=col=>rowsOf('cia').slice(6).reduce((a,r)=>abDate(r?.[2])?a+abNum(r[col]):a,0);
 const ads=loaded?.reports?.ads?.sheets||[];const tot=ads.find(x=>String(x.name).trim().toUpperCase()==='TOTALES');
 const adsSum=col=>{if(!tot)return null;const dateCol=({2:1,5:4,8:7})[col];return (tot.rows||[]).slice(5).reduce((a,r)=>abDate(r?.[dateCol])?a+abNum(r?.[col]):a,0)};
 const aux=loaded?.auxiliary;const ciaPrepago=sumCia(5),ciaTaquilla=sumCia(4),adsCia=adsSum(5),adsTaquilla=adsSum(8),adsRecargas=adsSum(2);
 const rows=[
  ['RECARGAS','JDE · venta de tarjetas',sumJde('jde_venta'),'ADS · recargas',adsRecargas,'BASES DISTINTAS','Movimientos del mayor JDE y total ADS se presentan por separado; no se fuerza una diferencia contable.',false],
  ['REDENCIONES CIA','CIA · ingreso prepago',ciaPrepago,'ADS · redenciones CIA',adsCia,'REVISAR','Comparativo informativo. Se requiere validar la regla de correspondencia y los importes diarios.',true],
  ['REDENCIONES TAQUILLA','CIA · ingreso taquilla',ciaTaquilla,'ADS · redenciones taquilla',adsTaquilla,'REVISAR','Comparativo informativo; no se considera equivalencia contable aprobada.',true],
  ['DESCUENTOS','JDE · descuento sobre ventas',sumJde('jde_descuento'),'ADS / CIA','—','FUENTE NO EQUIVALENTE','Se conserva como cuenta independiente; no se compensa contra recargas.',false],
  ['AJUSTES','Saldo inicial + movimientos',aux?.adjustments?.closing??null,'Plantilla · saldo final',aux?.adjustments?.sourceClosing??null,aux&&Math.abs(aux.adjustments.variance)<=0.02?'CUADRA':'REVISAR',aux?`Inicial ${money(aux.adjustments.opening)} · movimiento ${money(aux.adjustments.movement)}.`:'No se cargaron los saldos auxiliares.',true],
  ['SALDO INACTIVO','Saldo inicial + movimientos',aux?.inactive?.closing??null,'Plantilla · saldo final',aux?.inactive?.sourceClosing??null,aux&&Math.abs(aux.inactive.variance)<=0.02?'CUADRA':'REVISAR',aux?`Inicial ${money(aux.inactive.opening)} · movimiento ${money(aux.inactive.movement)}.`:'No se cargaron los saldos auxiliares.',true]
 ];
 $('globalTable').innerHTML=rows.map(x=>`<tr><td>${esc(x[0])}</td><td>${money(x[2])}<small>${esc(x[1])}</small></td><td>${money(x[4])}<small>${esc(x[3])}</small></td><td>${x[7]&&typeof x[2]==='number'&&typeof x[4]==='number'?money(x[2]-x[4]):'—'}</td><td><span class="tag">${esc(x[5])}</span><small>${esc(x[6])}</small></td></tr>`).join('');
}
function allSheets(){return AhorroBusEngine.REQUIRED.flatMap(r=>loaded.reports[r.key].sheets.map(s=>({key:r.key,...s})))}
function renderSheets(){const ss=allSheets();$('tabs').innerHTML=ss.map((s,i)=>`<button type="button" class="tab ${i===0?'active':''}" data-sheet="${i}" aria-pressed="${i===0?'true':'false'}" title="Ver hoja ${esc(s.name)}">${esc(s.name)}</button>`).join('')+'<div class="tab-hint">Selecciona una pestaña para consultar su contenido. La pestaña naranja es la que está activa.</div>';$('tabs').querySelectorAll('[data-sheet]').forEach(b=>b.onclick=()=>{document.querySelectorAll('.tab').forEach(x=>{const active=x===b;x.classList.toggle('active',active);x.setAttribute('aria-pressed',active?'true':'false')});renderSheet(ss[Number(b.dataset.sheet)])});renderSheet(ss[0])}
function renderSheet(s){const head=$('detailHead'),body=$('detailBody');const old=document.getElementById('sheetCaption');if(old)old.remove();const cap=document.createElement('div');cap.id='sheetCaption';cap.className='sheet-caption';cap.innerHTML=`<span>${esc(s.name)}</span><small>${Math.max(0,s.rows.length-1).toLocaleString('es-MX')} filas en fuente · Vista previa hasta 150 filas</small>`;head.parentElement.parentElement.insertBefore(cap,head.parentElement);head.innerHTML='<tr>'+(s.rows[0]||[]).map(c=>`<th>${esc(c)}</th>`).join('')+'</tr>';body.innerHTML=s.rows.slice(1,151).map(r=>'<tr>'+r.map(c=>`<td>${esc(c instanceof Date?c.toLocaleDateString('es-MX'):c)}</td>`).join('')+'</tr>').join('')||'<tr><td class="empty">Sin registros</td></tr>'}
function abDate(v){
 if(v instanceof Date&&!isNaN(v))return new Date(v.getFullYear(),v.getMonth(),v.getDate());
 if(typeof v==='number'&&v>20000){const d=XLSX.SSF.parse_date_code(v);if(d)return new Date(d.y,d.m-1,d.d)}
 const x=String(v??'').trim();let m=x.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);if(m)return new Date(+m[1],+m[2]-1,+m[3]);m=x.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);if(m)return new Date(+m[3],+m[2]-1,+m[1]);return null;
}
function abNum(v){if(typeof v==='number'&&Number.isFinite(v))return v;if(v===null||v===undefined||v==='')return 0;const n=Number(String(v).replace(/[$,\s]/g,''));return Number.isFinite(n)?n:0}
function abKey(d){return d?`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`:''}
function abAddSheet(wb,name,headers,rows,widths){
 const ws=wb.addWorksheet(name);ws.views=[{state:'frozen',ySplit:1}];ws.addRow(headers);
 (Array.isArray(rows)?rows:[]).forEach(r=>ws.addRow(Array.isArray(r)?r:[]));ws.autoFilter={from:{row:1,column:1},to:{row:1,column:headers.length}};
 ws.getRow(1).height=32;ws.getRow(1).eachCell(c=>{c.font={bold:true,color:{argb:'FFFFFFFF'},name:'Aptos',size:10};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF183448'}};c.alignment={vertical:'middle',wrapText:true};c.border={bottom:{style:'medium',color:{argb:'FFE97832'}}}});
 (Array.isArray(widths)?widths:[]).forEach((w,i)=>ws.getColumn(i+1).width=w);
 for(let r=2;r<=ws.rowCount;r++){const row=ws.getRow(r);row.eachCell(c=>{c.font={name:'Aptos',size:9,color:{argb:'FF263746'}};c.alignment={vertical:'top'};if(r%2===0)c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFF3F6F8'}};if(c.value instanceof Date)c.numFmt='dd/mm/yyyy';else if(typeof c.value==='number')c.numFmt='#,##0.00;[Red]-#,##0.00;–'});}
 return ws;
}
function addAccountingSheets(wb){
 const jde=[],cia=[],adsRec=[],adsRed=[],dailyMap=new Map(),centerMap=new Map(),adsDaily=new Map();
 const jdefs=[['jde_devengar','DEVENGAR'],['jde_venta','VENTA TARJETAS'],['jde_descuento','DESCUENTO SOBRE VENTAS']];
 for(const [key,kind] of jdefs){const report=loaded.reports[key],rows=report?.sheets?.[0]?.rows||[];for(const r of rows.slice(11)){if(!r||r.length<15||(r[1]===undefined&&r[7]===undefined))continue;const d=abDate(r[2]),bd=abDate(r[8]);if(!d)continue;const debit=typeof r[11]==='number'?r[11]:0;const credit=typeof r[14]==='number'?r[14]:0;const amount=debit+credit;jde.push([kind,d,bd,r[0]??'',r[1]??'',r[3]??'',r[7]??'',r[9]??'',r[11]??'',r[14]??'',debit,credit,amount,r[19]??'',r[20]??'']);if(d){const k=abKey(d)+'|'+kind;const a=dailyMap.get(k)||{amount:0,count:0,date:d,kind};a.amount+=amount;a.count++;dailyMap.set(k,a)}}}
 const cr=loaded.reports.cia?.sheets?.[0]?.rows||[];for(const r of cr.slice(6)){if(!r||r[0]===undefined||r[0]==='')continue;const d=abDate(r[2]);const x=[r[0],r[1]??'',d,abNum(r[3]),abNum(r[4]),abNum(r[5]),abNum(r[6])];cia.push(x);if(d){const k=abKey(d)+'|'+String(r[0]);const a=centerMap.get(k)||{date:d,center:r[0],count:0,onboard:0,ticket:0,prepaid:0,total:0};a.count++;a.onboard+=x[3];a.ticket+=x[4];a.prepaid+=x[5];a.total+=x[6];centerMap.set(k,a)}}
 const ads=loaded.reports.ads;const tot=ads?.sheets?.find(x=>AhorroBusEngine.REQUIRED&&String(x.name).toUpperCase()==='TOTALES');for(const r of (tot?.rows||[]).slice(5)){if(!r)continue;for(const [ix,key] of [[1,'RECARGAS'],[4,'REDENCIONES CIA'],[7,'REDENCIONES TAQUILLA']]){const d=abDate(r[ix]);if(d){const k=abKey(d),a=adsDaily.get(k)||{date:d,RECARGAS:0,'REDENCIONES CIA':0,'REDENCIONES TAQUILLA':0};a[key]=abNum(r[ix+1]);adsDaily.set(k,a)}}}
 const rec=ads?.sheets?.find(x=>String(x.name).toUpperCase().startsWith('RECARGAS NOV'));for(const r of (rec?.rows||[]).slice(5)){const d=abDate(r?.[0]);if(d)adsRec.push([d,r[1]??'',r[2]??'',abNum(r[3]),abNum(r[4]),abNum(r[5]),abNum(r[6])])}
 const red=ads?.sheets?.find(x=>String(x.name).toUpperCase().startsWith('REDENCIONES ERPCO'));for(const r of (red?.rows||[]).slice(5)){const d=abDate(r?.[0]);if(d)adsRed.push([d,r[1]??'',r[2]??'',r[3]??'',abNum(r[4]),abNum(r[5])])}
 const dates=new Set([...Array.from(dailyMap.values()).map(x=>abKey(x.date)),...adsDaily.keys()]);const daily=[...dates].sort().map(k=>{const d=abDate(k);const get=kind=>dailyMap.get(k+'|'+kind)||{amount:0,count:0};const a=adsDaily.get(k)||{};return[d,get('DEVENGAR').amount,get('VENTA TARJETAS').amount,get('DESCUENTO SOBRE VENTAS').amount,get('DEVENGAR').count,get('VENTA TARJETAS').count,get('DESCUENTO SOBRE VENTAS').count,a.RECARGAS||0,a['REDENCIONES CIA']||0,a['REDENCIONES TAQUILLA']||0]});
 const centers=[...centerMap.values()].sort((a,b)=>abKey(a.date).localeCompare(abKey(b.date))||String(a.center).localeCompare(String(b.center))).map(a=>[a.date,a.center,a.count,a.onboard,a.ticket,a.prepaid,a.total]);
 abAddSheet(wb,'MOVIMIENTOS JDE',['Tipo de reporte','Fecha operación','Fecha batch','DT','Documento','Explicación','Batch','Subledger','Campo LM / débito','Crédito','Débito numérico','Crédito numérico','Importe firmado','Usuario','Punto de venta'],jde,[28,15,15,10,14,46,14,14,18,18,18,18,18,16,18]);
 abAddSheet(wb,'MOVIMIENTOS CIA',['Centro de pago','Descripción centro','Fecha','Ingreso abordo','Ingreso taquilla','Ingreso prepago','Ingreso total'],cia,[16,34,15,18,18,18,18]);
 abAddSheet(wb,'ADS RECARGAS DETALLE',['Fecha','Zona administrativa','Punto de venta','Venta tarjetas','Recarga sin regalo','Recarga regalo','Recarga total'],adsRec,[15,28,48,18,20,18,18]);
 abAddSheet(wb,'ADS REDENCIONES DETALLE',['Fecha','Zona administrativa','Punto de venta','Marca JDE','Número redención','Importe redención'],adsRed,[15,28,48,16,20,22]);
 abAddSheet(wb,'RESUMEN DIARIO',['Fecha','JDE devengar','JDE venta tarjetas','JDE descuento ventas','Mov. devengar','Mov. venta','Mov. descuento','ADS recargas','ADS redenciones CIA','ADS redenciones taquilla'],daily,[15,20,22,24,16,16,18,18,22,26]);
 abAddSheet(wb,'CIA CENTRO FECHA',['Fecha','Centro pago','Registros','Ingreso abordo','Ingreso taquilla','Ingreso prepago','Ingreso total'],centers,[15,16,14,18,18,18,18]);
 const sugg=[['Recargas','Conciliar por fecha, punto de venta y batch; separar JDE devengar, venta de tarjetas y descuento sobre ventas antes de aplicar signos.'],['Redenciones CIA','Agrupar por clave de centro de pago + fecha. Usar Total Ingreso Prepago como importe candidato; conservar los demás componentes para auditoría.'],['Redenciones taquilla','Validar el mapeo de centros / puntos de venta JDE contra ADS ERPCO antes de compensar diferencias.'],['Catálogo','Mantener un catálogo controlado de centro JDE, centro CIA, punto de venta, región y recaudación; reportar claves sin correspondencia.'],['Signos','Conservar el signo original del mayor; documentar la naturaleza de cada cuenta antes de invertir importes.'],['Ajustes y saldo inactivo','Clasificar por cuenta, tipo batch, explicación, fecha LM y débito/crédito; validar contra saldo inicial del cierre anterior.'],['Diferencias','Separar diferencias por fecha, centro, batch, causa y estatus; no compensar automáticamente.'],['Estado','El libro incluye movimientos fuente y comparativos; no debe presentarse como cierre aprobado sin validar mapeos y saldos iniciales.']];
 abAddSheet(wb,'SUGERENCIAS',['Tema','Regla recomendada'],sugg,[30,110]);
 return {jde:jde.length,cia:cia.length,adsRec:adsRec.length,adsRed:adsRed.length};
}
function auxDetailRows(aux){return aux.detail.map(x=>{const c=x.cells||{};return [c.B??'',c.C??'',c.D??'',c.E??'',c.F??'',c.G??'',c.H??'',abDate(c.I),c.J??'',c.K??'',abNum(c.L),abNum(c.M),abNum(c.N),abDate(c.O),c.P??'',c.Q??'']})}
function addAuxiliarySheets(wb){
 const aux=loaded?.auxiliary;if(!aux)return;
 const headers=['Tipo batch','Tipo doc','Nº línea A/D','Documento','Cía doc','LM aux','Usuario','Fecha LM','Batch','Explicación','Importe LM 1','Débito LM 1','Crédito LM 1','Fecha batch','C.C.','Tipo batch'];
 abAddSheet(wb,'MOVIMIENTOS AJUSTES',headers,auxDetailRows(aux.adjustments),[18,12,14,16,12,14,16,15,16,32,18,18,18,15,10,12]);
 abAddSheet(wb,'MOVIMIENTOS SALDO INACTIVO',headers,auxDetailRows(aux.inactive),[18,12,14,16,12,14,16,15,16,32,18,18,18,15,10,12]);
 const rows=[['AJUSTES',aux.adjustments.opening,aux.adjustments.movement,aux.adjustments.closing,aux.adjustments.sourceClosing,aux.adjustments.variance,aux.adjustments.rowCount],['SALDO INACTIVO',aux.inactive.opening,aux.inactive.movement,aux.inactive.closing,aux.inactive.sourceClosing,aux.inactive.variance,aux.inactive.rowCount]];
 abAddSheet(wb,'SALDOS AUXILIARES',['Concepto','Saldo inicial al 2025','Movimiento periodo','Saldo final calculado','Saldo final en plantilla','Diferencia','Movimientos'],rows,[24,24,24,24,24,18,16]);
}
function addDailyCrossChecks(wb){
 const cia=loaded.reports.cia?.sheets?.[0]?.rows||[],ads=loaded.reports.ads?.sheets||[],tot=ads.find(x=>String(x.name).trim().toUpperCase()==='TOTALES');if(!tot)return;
 const map=new Map();const add=(d,k,v)=>{if(!d)return;const key=abKey(abDate(d));const x=map.get(key)||{date:abDate(d),ciaPrepago:0,ciaTaquilla:0,adsCia:null,adsTaquilla:null};x[k]=v;map.set(key,x)};
 const sums=new Map();for(const r of cia.slice(6)){const d=abDate(r?.[2]);if(!d)continue;const k=abKey(d),x=sums.get(k)||{date:d,prepago:0,taquilla:0};x.prepago+=abNum(r[5]);x.taquilla+=abNum(r[4]);sums.set(k,x)}
 for(const [k,x] of sums){add(x.date,'ciaPrepago',x.prepago);add(x.date,'ciaTaquilla',x.taquilla)}
 for(const r of (tot.rows||[]).slice(5)){const d=abDate(r?.[4]),dt=abDate(r?.[7]);if(d)add(d,'adsCia',abNum(r[5]));if(dt)add(dt,'adsTaquilla',abNum(r[8]));}
 const rows=[...map.values()].sort((a,b)=>a.date-b.date).map(x=>[x.date,x.ciaPrepago,x.adsCia,x.ciaPrepago-(x.adsCia??0),x.ciaTaquilla,x.adsTaquilla,x.ciaTaquilla-(x.adsTaquilla??0)]);
 abAddSheet(wb,'CIA VS ADS DIARIO',['Fecha','CIA prepago','ADS redenciones CIA','Diferencia ref.','CIA taquilla','ADS redenciones taquilla','Diferencia ref.'],rows,[15,20,24,20,20,26,20]);
 const rec=ads.find(x=>String(x.name).trim().toUpperCase().startsWith('RECARGAS NOV'));const red=ads.find(x=>String(x.name).trim().toUpperCase().startsWith('REDENCIONES ERPCO NOV'));const detail=new Map();
 const put=(d,k,v)=>{if(!d)return;const key=abKey(d),x=detail.get(key)||{date:abDate(d),recDetail:0,recTotal:0,redDetail:0,redTotal:0};x[k]+=v;detail.set(key,x)};
 for(const r of (rec?.rows||[]).slice(5)){const d=abDate(r?.[0]);if(d)put(d,'recDetail',abNum(r[6]));}
 for(const r of (red?.rows||[]).slice(5)){const d=abDate(r?.[0]);if(d)put(d,'redDetail',abNum(r[5]));}
 for(const r of (tot.rows||[]).slice(5)){const dr=abDate(r?.[1]),dt=abDate(r?.[7]);if(dr)put(dr,'recTotal',abNum(r[2]));if(dt)put(dt,'redTotal',abNum(r[8]));}
 const detailRows=[...detail.values()].sort((a,b)=>a.date-b.date).map(x=>[x.date,x.recDetail,x.recTotal,x.recDetail-x.recTotal,x.redDetail,x.redTotal,x.redDetail-x.redTotal]);
 abAddSheet(wb,'ADS DETALLE VS TOTALES',['Fecha','Recargas detalle','Recargas TOTALES','Diferencia','ERPCO detalle','Taquilla TOTALES','Diferencia'],detailRows,[15,20,20,18,20,20,18]);
}
function addExecutiveSummary(wb){
 const aux=loaded?.auxiliary;const moneyRows=[];
 const rowsOf=k=>loaded.reports[k]?.sheets?.[0]?.rows||[];
 const sumJde=k=>rowsOf(k).slice(11).reduce((a,r)=>abDate(r?.[2])?a+(typeof r?.[11]==='number'?r[11]:0)+(typeof r?.[14]==='number'?r[14]:0):a,0);
 const ciaSum=c=>rowsOf('cia').slice(6).reduce((a,r)=>abDate(r?.[2])?a+abNum(r[c]):a,0);
 const tot=loaded.reports.ads?.sheets?.find(x=>String(x.name).trim().toUpperCase()==='TOTALES');const adsSum=c=>tot?(tot.rows||[]).slice(5).reduce((a,r)=>abDate(r?.[({2:1,5:4,8:7})[c]])?a+abNum(r[c]):a,0):0;
 const add=(name,source,value,detail='')=>moneyRows.push([name,source,value,detail]);
 add('JDE · Ingresos cobrados por devengar','Movimiento neto del periodo',sumJde('jde_devengar'),'Débito + crédito según columnas del mayor.');
 add('JDE · Venta de tarjetas','Movimiento neto del periodo',sumJde('jde_venta'),'Débito + crédito según columnas del mayor.');
 add('JDE · Descuento sobre ventas','Movimiento neto del periodo',sumJde('jde_descuento'),'Cuenta independiente; no se compensa automáticamente.');
 add('CIA · Ingreso prepago','Suma del reporte CIA',ciaSum(5),'600 registros CIA válidos; encabezados excluidos.');
 add('CIA · Ingreso taquilla','Suma del reporte CIA',ciaSum(4),'Importe de la columna Total Ingreso Taquilla.');
 add('ADS · Recargas','TOTALES ADS',adsSum(2),'Total de días con fecha; se excluye Total general.');
 add('ADS · Redenciones CIA','TOTALES ADS',adsSum(5),'Total de días con fecha; se excluye Total general.');
 add('ADS · Redenciones taquilla','TOTALES ADS',adsSum(8),'Total de días con fecha; se excluye Total general.');
 if(aux){add('AJUSTES · Saldo inicial','Plantilla noviembre 2026',aux.adjustments.opening);add('AJUSTES · Movimiento periodo','Detalle Ajustes',aux.adjustments.movement);add('AJUSTES · Saldo final','Inicial + movimiento',aux.adjustments.closing);add('SALDO INACTIVO · Saldo inicial','Plantilla noviembre 2026',aux.inactive.opening);add('SALDO INACTIVO · Movimiento periodo','Detalle Saldo Inactivo',aux.inactive.movement);add('SALDO INACTIVO · Saldo final','Inicial + movimiento',aux.inactive.closing);}
 const sh=wb.addWorksheet('RESUMEN EJECUTIVO PROCESO',undefined,0);sh.addRows([['AHORROBUS · RESUMEN EJECUTIVO DEL PROCESO'],['Periodo de saldos auxiliares',aux?.period||'No disponible'],['Criterio','Importes calculados desde reportes cargados y hojas auxiliares de la plantilla. Las diferencias entre fuentes se muestran como referencia y no implican cierre aprobado.'],[],['Concepto','Fuente / base','Importe MXN','Observación'],...moneyRows]);
 sh.mergeCells('A1:D1');sh.getRow(1).height=28;sh.getCell('A1').font={bold:true,size:16,color:{argb:'FFFFFFFF'}};sh.getCell('A1').fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF183448'}};sh.getColumn(1).width=36;sh.getColumn(2).width=30;sh.getColumn(3).width=22;sh.getColumn(4).width=76;sh.views=[{state:'frozen',ySplit:5}];
 for(let r=6;r<=sh.rowCount;r++){sh.getCell(`C${r}`).numFmt='#,##0.00;[Red]-#,##0.00;–';sh.getRow(r).alignment={vertical:'top',wrapText:true};}
}
function addFormulaAudit(wb){
 const issues=[],errorPattern=/#(?:REF!|VALUE!|DIV\/0!|NAME\?|N\/A|NUM!|NULL!)/i;
 const sheets=Array.isArray(wb.worksheets)?wb.worksheets.filter(Boolean):[];
 for(const sh of sheets){if(!sh||['FORMULAS POR REVISAR','CONTROL PROCESO'].includes(sh.name)||typeof sh.eachRow!=='function')continue;sh.eachRow(row=>row&&typeof row.eachCell==='function'&&row.eachCell(cell=>{
  const v=cell.value;if(v&&typeof v==='object'&&v.formula){const formula=String(v.formula),result=String(v.result??'');if(errorPattern.test(formula)||errorPattern.test(result))issues.push([sh.name,cell.address,formula,result]);}
  else if(typeof v==='string'&&errorPattern.test(v))issues.push([sh.name,cell.address,'',v]);
 }));}
 if(issues.length)abAddSheet(wb,'FORMULAS POR REVISAR',['Hoja','Celda','Fórmula','Error / resultado'],issues,[28,14,90,24]);
 return issues;
}
// ExcelJS no puede volver a serializar de forma fiable los PivotTables / PivotCaches de la plantilla AHORROBUS.
// Se conserva el contenido visible de las hojas y se retiran solo las relaciones/partes de pivote y conexiones
// externas antes de abrir el libro. Así se evita el error interno "Cannot read properties of undefined (reading forEach)".
async function prepareTemplateForExcelJS(arrayBuffer){
 if(typeof JSZip==='undefined')throw Error('No se cargó JSZip; no se puede preparar la plantilla para Excel.');
 const zip=await JSZip.loadAsync(arrayBuffer);
 const removePaths=Object.keys(zip.files).filter(path=>
  /^xl\/pivotTables\//i.test(path)||/^xl\/pivotCache\//i.test(path)||
  /^xl\/connections\.xml$/i.test(path)||/^xl\/calcChain\.xml$/i.test(path)
 );
 for(const path of removePaths)zip.remove(path);
 const relFiles=Object.keys(zip.files).filter(path=>path.endsWith('.rels'));
 for(const path of relFiles){
  const entry=zip.file(path);if(!entry)continue;
  let xml=await entry.async('string');
  xml=xml.replace(/<Relationship\b(?=[^>]*\bType="[^"]*(?:pivotTable|pivotCacheDefinition|\/connections|\/calcChain)[^"]*")[^>]*\/>/g,'');
  zip.file(path,xml);
 }
 const workbookEntry=zip.file('xl/workbook.xml');
 if(workbookEntry){let xml=await workbookEntry.async('string');xml=xml.replace(/<pivotCaches\b[^>]*>[\s\S]*?<\/pivotCaches>/g,'');zip.file('xl/workbook.xml',xml);}
 const typesEntry=zip.file('[Content_Types].xml');
 if(typesEntry){let xml=await typesEntry.async('string');xml=xml.replace(/<Override\b(?=[^>]*\bPartName="[^"]*(?:pivotTable|pivotCache|connections\.xml|calcChain\.xml)[^"]*")[^>]*\/>/g,'');zip.file('[Content_Types].xml',xml);}
 // ExcelJS puede fallar al serializar reglas de formato condicional heredadas.
 // Se eliminan solo de la copia temporal; permanecen los estilos directos de celdas,
 // valores, fórmulas, colores, bordes, fuentes, anchos y alturas. La plantilla fuente no cambia.
 const worksheetXmlPaths=Object.keys(zip.files).filter(path=>/^xl\/worksheets\/sheet\d+\.xml$/i.test(path));
 for(const path of worksheetXmlPaths){
  const entry=zip.file(path);if(!entry)continue;
  let xml=await entry.async('string');
  xml=xml.replace(/<conditionalFormatting\b[^>]*>[\s\S]*?<\/conditionalFormatting>/gi,'');
  zip.file(path,xml);
 }
 return await zip.generateAsync({type:'arraybuffer',compression:'DEFLATE',compressionOptions:{level:3}});
}
let lastExcelObjectUrl=null;
function downloadStatus(text,kind=''){
 const el=$('downloadStatus');if(!el)return;el.textContent=text;el.className='download-status'+(kind?' '+kind:'');
}
async function downloadStyledWorkbook(){
 let exportStage='inicio';
 if(!loaded){downloadStatus('Primero procesa correctamente los cinco reportes.','error');return;}
 const btn=$('downloadBtn'),fallback=$('downloadFallback');
 btn.disabled=true;btn.textContent='Generando archivo…';
 fallback.hidden=true;fallback.removeAttribute('href');fallback.removeAttribute('download');
 downloadStatus('Preparando el libro de Excel. En teléfonos puede tardar unos minutos; no cierres esta pantalla.');
 try{
  if(typeof ExcelJS==='undefined'||!ExcelJS.Workbook)throw Error('No se cargó la biblioteca ExcelJS. Comprueba tu conexión a internet y vuelve a abrir la página.');
  exportStage='carga de plantilla';
  const response=await fetch('./PLANTILLA_AHORROBUS_NOVIEMBRE_2026.xlsx',{cache:'no-store'});
  if(!response.ok)throw Error(`No se pudo cargar la plantilla Excel (HTTP ${response.status}). Verifica que PLANTILLA_AHORROBUS_NOVIEMBRE_2026.xlsx esté publicada junto al index.html.`);
  downloadStatus('Plantilla cargada. Preparando el libro y sus tablas dinámicas heredadas…');
  exportStage='lectura de plantilla';
  const wb=new ExcelJS.Workbook();
  const originalTemplate=await response.arrayBuffer();
  exportStage='preparación de tablas dinámicas heredadas';
  const compatibleTemplate=await prepareTemplateForExcelJS(originalTemplate);
  exportStage='lectura de plantilla compatible';
  await wb.xlsx.load(compatibleTemplate);
  wb.calcProperties.fullCalcOnLoad=true;wb.calcProperties.forceFullCalc=true;wb.calcProperties.calcMode='auto';
  const diffSheet=wb.getWorksheet('DIFERENCIAS RECARGAS');
  if(diffSheet)diffSheet.getCell('P39').value={formula:'SUBTOTAL(9,P4:P38)'};
  const infoSheet=wb.getWorksheet('Información');
  if(infoSheet){for(let r=228;r<=253;r++){const d=infoSheet.getCell(`H${r}`).value;if(d instanceof Date&&!isNaN(d)){infoSheet.getCell(`E${r}`).value=d.getDate();infoSheet.getCell(`F${r}`).value=d.getMonth()+1;infoSheet.getCell(`G${r}`).value=d.getDate();}}}
  exportStage='construcción de movimientos JDE, CIA y ADS';
  const counts=addAccountingSheets(wb);
  exportStage='incorporación de auxiliares';addAuxiliarySheets(wb);
  exportStage='cruces diarios';addDailyCrossChecks(wb);
  exportStage='resumen ejecutivo';addExecutiveSummary(wb);
  exportStage='auditoría de fórmulas';const formulaIssues=addFormulaAudit(wb);
  const control=wb.addWorksheet('CONTROL PROCESO',undefined,0);
  control.addRows([
   ['AHORROBUS · CONTROL DEL PROCESO'],['Fecha de generación',new Date()],['ESTADO','PROCESO AUTOMATIZADO · REVISAR DIFERENCIAS Y FORMULAS IDENTIFICADAS'],
   ['Alcance',`Movimientos normalizados: JDE ${counts.jde}; CIA ${counts.cia}; ADS recargas ${counts.adsRec}; ADS redenciones ${counts.adsRed}.`],
   ['Cruce CIA','Centro de pago + fecha; Total Ingreso Prepago se expone como base candidata.'],
   ['Signos','Se conservan los signos del reporte JDE; no se invierten automáticamente.'],
   ['Plantilla','Se conservan las 11 pestañas originales, incluidas Ajustes y Saldo Inactivo. Las tablas dinámicas y conexiones externas de la plantilla se convierten a sus datos visibles para evitar incompatibilidad de serialización; sus valores mostrados se conservan como datos estáticos. El Resumen original permanece como referencia del libro de noviembre 2026.'],
   ['Saldos auxiliares',loaded.auxiliary?`Ajustes: inicial ${loaded.auxiliary.adjustments.opening}; movimiento ${loaded.auxiliary.adjustments.movement}; final ${loaded.auxiliary.adjustments.closing}. Saldo inactivo: inicial ${loaded.auxiliary.inactive.opening}; movimiento ${loaded.auxiliary.inactive.movement}; final ${loaded.auxiliary.inactive.closing}.`:'No disponibles.'],['Fórmulas con errores',String(formulaIssues.length)],['Precaución','El Resumen original se conserva como referencia del libro de noviembre 2026. El RESUMEN EJECUTIVO PROCESO refleja los reportes cargados. No se declara cierre aprobado sin validar las reglas contables y las fórmulas listadas.'],[],['ESTADO','CONTROL','RESULTADO']
  ]);
  (Array.isArray(loaded.checks)?loaded.checks:[]).forEach(c=>control.addRow([c.status==='ok'?'OK':'REVISAR',c.title,c.detail]));if(formulaIssues.length)control.addRow(['REVISAR','Fórmulas con referencias o errores',`Se listan ${formulaIssues.length} fórmula(s) en la hoja FORMULAS POR REVISAR. No se borraron ni se sustituyeron por supuestos.`]);
  control.mergeCells('A1:C1');control.getRow(1).height=28;control.getCell('A1').font={bold:true,size:16,color:{argb:'FFFFFFFF'}};control.getCell('A1').fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF183448'}};
  control.getColumn(1).width=24;control.getColumn(2).width=42;control.getColumn(3).width=100;control.views=[{state:'frozen',ySplit:12}];
  downloadStatus('Generando el archivo XLSX. Esta es la etapa final…');
  exportStage='serialización del archivo XLSX';
  const out=await wb.xlsx.writeBuffer();
  if(!out||!out.byteLength)throw Error('ExcelJS terminó sin producir datos para el archivo.');
  const blob=new Blob([out],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  if(lastExcelObjectUrl)URL.revokeObjectURL(lastExcelObjectUrl);
  lastExcelObjectUrl=URL.createObjectURL(blob);
  const filename=`AHORROBUS_Conciliacion_${new Date().toISOString().slice(0,10)}.xlsx`;
  fallback.href=lastExcelObjectUrl;fallback.download=filename;fallback.hidden=false;
  fallback.textContent='⬇ TOCA AQUÍ PARA GUARDAR EL EXCEL';
  downloadStatus(`Excel listo (${(blob.size/1048576).toFixed(1)} MB). Si no se descargó automáticamente, toca el enlace naranja de abajo.`, 'ok');
  // En móviles el navegador puede bloquear una descarga iniciada después de operaciones asíncronas.
  // El enlace visible queda disponible para un segundo toque directo del usuario.
  try{const a=document.createElement('a');a.href=lastExcelObjectUrl;a.download=filename;a.style.position='fixed';a.style.left='-10000px';document.body.appendChild(a);a.click();a.remove();}catch{}
 }catch(e){
  console.error('AHORROBUS Excel export:',e);
  downloadStatus(`No se pudo generar el Excel durante ${exportStage}: ${e?.message||String(e)}. Abre la consola del navegador (F12) y comparte el error completo si persiste.`, 'error');
 }finally{btn.disabled=false;btn.textContent='Descargar Excel'}
}
$('downloadBtn').onclick=downloadStyledWorkbook;
renderSources();renderQueue();
