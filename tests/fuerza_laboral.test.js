const M=require('/home/claude/informes-seguridad/js/mensual.js');
const XLSX=require('/home/claude/informes-seguridad/lib/xlsx.full.min.js');
const fs=require('fs');
const D='/home/claude/m/';
for (const [U,fl,ax] of [['PALLANCATA','Fuerza Laboral PALLANCATA - Octubre 2026 (4).xlsx','4.- Anexos A, A-II, 24,25,26,27,28,29,30 Pallancata Octubre 2026 (2).xlsx'],['SELENE','Fuerza Laboral SELENE Octubre-  2026 (4).xlsx','4.- Anexos A, A-II, 24,25,26,27,28,29,30 Selene Octubre 2026 (2).xlsx']]){
  const F=M.leerFuerzaLaboral(XLSX,XLSX.read(fs.readFileSync(D+fl)),U);
  console.log(U,'cia',F.cia.length,'eecc',F.eecc.length,'vis',F.visitas.length,'ev',F.eventuales.length,F.warn);
  const A=M.anexoA(F,U,{});
  A.forEach(r=>console.log('  A',r.nombre.padEnd(45),r.v.join(','),r.ruc));
  const P=M.leerAnexosPrevios(XLSX,XLSX.read(fs.readFileSync(D+ax)));
  const HH=M.horasHombre(F,U,2026,10,P.companias.map(c=>c.nombre),{});
  let tot=0,diff=[];
  HH.rows.forEach(r=>{tot+=r.hh; const p=P.companias.find(c=>c.nombre===r.nombre); const old=p?p.meses[9]:null; if(old!==r.hh) diff.push([r.nombre,r.emp,r.obr,r.ev,r.evDias,r.hh,old,r.fuentes.join('|')]);});
  console.log(' HH total',tot); diff.forEach(d=>console.log('  diff',JSON.stringify(d)));
}
