const M=require('/home/claude/informes-seguridad/js/mensual.js');
const W=require('/home/claude/informes-seguridad/js/mensual-xlsx.js');
const XLSX=require('/home/claude/informes-seguridad/lib/xlsx.full.min.js');
const fs=require('fs'); const D='/home/claude/m/';
const ce=XLSX.utils.sheet_to_json(XLSX.read(fs.readFileSync('/home/claude/data/evento.xlsx')).Sheets['Eventos'],{defval:''});
for (const [U,fl,ax] of [['PALLANCATA','Fuerza Laboral PALLANCATA - Octubre 2026 (4).xlsx','4.- Anexos A, A-II, 24,25,26,27,28,29,30 Pallancata Octubre 2026 (2).xlsx'],['SELENE','Fuerza Laboral SELENE Octubre-  2026 (4).xlsx','4.- Anexos A, A-II, 24,25,26,27,28,29,30 Selene Octubre 2026 (2).xlsx']]){
  const F=M.leerFuerzaLaboral(XLSX,XLSX.read(fs.readFileSync(D+fl)),U);
  const buf=fs.readFileSync(D+ax);
  const P=M.leerAnexosPrevios(XLSX,XLSX.read(buf));
  const ev=M.eventosMes(ce,U,2026,10);
  ev.forEach(e=>{ if(e.clase==='INC'){e.tipoTabla=6} if(e.clase==='ATP'){e.tipoTabla=5;e.dias=10} });
  console.log(U,'eventos',ev.map(e=>[e.codigo,e.clase,e.empresa,e.nota].join(' ')));
  const mdl=M.construirMes(U,2026,10,{fl:F,previo:P,eventos:ev},{});
  console.log(' warn',mdl.warn); const T=mdl.T;
  console.log(' T',JSON.stringify({emp:T.emp,obr:T.obr,inc:T.inc,incA:T.incA,incap:T.incap,incapA:T.incapA,dias:T.dias,diasA:T.diasA,hh:T.hh,hhA:T.hhA,IF:T.IF.toFixed(2),IFA:T.IFA.toFixed(2),IS:T.IS.toFixed(2),ISA:T.ISA.toFixed(2),IA:T.IA.toFixed(2),IAA:T.IAA.toFixed(2)}));
  fs.writeFileSync('/tmp/anexos_'+U+'.xlsx', W.escribirAnexos(buf,mdl,{}));
}
