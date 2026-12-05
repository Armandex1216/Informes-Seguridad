const M=require('/home/claude/informes-seguridad/js/mensual.js');
const XLSX=require('/home/claude/informes-seguridad/lib/xlsx.full.min.js');
const fs=require('fs');const D='/home/claude/m/cpis/';
const areas=M.CPI_AREAS.map(()=>null), pob=M.CPI_AREAS.map(()=>0);
for(const f of fs.readdirSync(D)){ const wb=XLSX.read(fs.readFileSync(D+f)); const c=M.leerCpiArea(XLSX,wb); const i=M.areaCpiIdx(c.area); console.log(f.slice(0,34).padEnd(35),c.area.padEnd(16),'pob',c.poblacion,c.combinado?'comb':'', c.v.map(x=>+(+x).toFixed(3)).join(' '),c.total.toFixed(3)); if(i>=0){areas[i]=c.v; pob[i]=c.poblacion||0;}}
console.log('pob',pob.join(','),'CPI',M.cpiPonderado(areas.map(a=>a?a.reduce((s,x)=>s+(+x||0),0):null),pob));
