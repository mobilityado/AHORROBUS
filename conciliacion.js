/* Lector genérico de reportes. No inventa reglas contables.
   Lee XLS/XLSX con SheetJS y conserva hojas/filas/columnas. */
const AhorroBusEngine=(()=>{
 const REQUIRED=[
  {key:"jde_devengar",label:"JDE · Ingresos cobrados por devengar",match:["INGRESOS COBRADOS POR DEVENGAR"]},
  {key:"cia",label:"CIA · Redenciones",match:["CIA","REDENCIONES"]},
  {key:"jde_venta",label:"JDE · Venta de tarjetas",match:["VENTA DE TARJETAS"]},
  {key:"jde_descuento",label:"JDE · Descuento sobre ventas",match:["DESCUENTO SOBRE VENTAS"]},
  {key:"ads",label:"ADS · Cifras",match:["CIFRAS ADS"]}
 ];
 function normalize(s){return String(s||"").normalize("NFD").replace(/[\u0300-\u036f]/g,"").toUpperCase().replace(/[^A-Z0-9]+/g," " ).trim()}
 function classify(name){const n=normalize(name);return REQUIRED.find(r=>r.match.every(m=>n.includes(normalize(m))))||null}
 async function readFile(file){const data=await file.arrayBuffer();const wb=XLSX.read(data,{type:"array",cellDates:true});return {name:file.name,workbook:wb,sheets:wb.SheetNames.map(sheetName=>{const ws=wb.Sheets[sheetName];return {name:sheetName,rows:XLSX.utils.sheet_to_json(ws,{header:1,defval:"",raw:false}),ref:ws["!ref"]||""}})}}
 async function load(files){const out={reports:{},errors:[]};for(const file of files){const kind=classify(file.name);if(!kind){out.errors.push(`No se reconoció el tipo de reporte: ${file.name}`);continue}if(out.reports[kind.key]){out.errors.push(`Se seleccionó más de un archivo para: ${kind.label}`);continue}try{out.reports[kind.key]=await readFile(file)}catch(e){out.errors.push(`No se pudo leer ${file.name}: ${e.message}`)}}for(const r of REQUIRED)if(!out.reports[r.key])out.errors.push(`Falta el archivo: ${r.label}`);return out}
 function createWorkbook(result){const wb=XLSX.utils.book_new();for(const r of REQUIRED){const report=result.reports[r.key];if(!report)continue;for(const s of report.sheets){const ws=XLSX.utils.aoa_to_sheet(s.rows);const base=(r.key+"_"+s.name).slice(0,31).replace(/[\\/?*[\]:]/g," ");XLSX.utils.book_append_sheet(wb,ws,base||"Datos")}}const info=[["AHORROBUS · CONSOLIDADO DE REPORTES"],["Generado",new Date().toLocaleString("es-MX")],["Nota","Consolidado de datos fuente; no representa todavía la conciliación contable final."],[],["Reporte","Archivo","Hojas","Rango detectado"]];for(const r of REQUIRED){const p=result.reports[r.key];if(p)info.push([r.label,p.name,p.sheets.map(s=>s.name).join(" | "),p.sheets.map(s=>s.ref).join(" | ")])}XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(info),"Control de carga");return wb}
 return {REQUIRED,load,createWorkbook};
})();