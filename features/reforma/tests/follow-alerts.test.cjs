const {test}=require('node:test'),assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),C=require('../core.js');
const source=fs.readFileSync(require.resolve('../app.js'),'utf8');
const row=(account,stage='B - Negotiate',close_date='2026-11-27',amount=100)=>({account,stage,close_date,amount,amount_basis:'saas',opportunity:'Contrato',operation_id:account});
function clock(instant){return class extends Date{constructor(...args){super(...(args.length?args:[instant]));}};}
function render(rows,instant='2026-11-30T12:00:00Z'){
 const code=source.slice(source.indexOf(' function follow(c)'),source.indexOf(' function history(c)'))+';follow';
 return vm.runInNewContext(code,{s:{filter:'all',search:'',reviews:[],followSort:'',followMonth:'all',followStages:[],followMin:'',followMax:''},C,esc:String,money:String,fd:String,Date:clock(instant)})({current:rows,date:'2026-11-24'});
}
function isAlert(html,account){const match=html.match(new RegExp('<tr([^>]*)><td>'+account+'</td>'));assert(match,'Missing row '+account);return match[1].includes('rf-follow-row-alert');}
test('default Seguimiento includes A–H and excludes all three closed stages; manual selection and logout work',()=>{
 const input=C.STAGES.map((stage,i)=>row('ACCOUNT'+i,stage,'2026-11-30'));
 const window={ReformaCore:{...C,summarize:()=>({current:input})},ReformaExport:{fmtDate:String,money:String}};
 vm.runInNewContext(source.replace(' window.BDReforma={',' window.followPreview=()=>follow(ctx()); window.BDReforma={'),{window,render(){},Date:clock('2026-11-30T12:00:00Z')});
 const api=window.BDReforma;
 function checkDefault(){const html=window.followPreview();assert.match(html,/8 de 11 oportunidades/);C.STAGES.forEach((stage,i)=>assert.equal(html.includes('<td>ACCOUNT'+i+'</td>'),!stage.startsWith('Closed ')));}
 checkDefault();api.followStagesClear();assert.match(window.followPreview(),/11 de 11 oportunidades/);api.set('followSort','amount-desc');api.set('tab','dashboard');api.set('tab','follow');assert.match(window.followPreview(),/11 de 11 oportunidades/);api.reset();checkDefault();
});
test('overdue uses today rather than the selected report, flags Nurturing, and ignores closed records',()=>{
 const input=[row('PAST'),row('TODAY','B - Negotiate','2026-11-30'),row('FUTURE','B - Negotiate','2026-12-01'),row('MISSING','B - Negotiate',null),row('NURTURING','H - Nurturing'),...['Closed Won','Closed Lost','Closed No Decision'].map((stage,i)=>row('CLOSED'+i,stage))];
 const before=JSON.stringify(input),html=render(input);
 assert(isAlert(html,'PAST'));assert(isAlert(html,'NURTURING'));for(const name of ['TODAY','FUTURE','MISSING','CLOSED0','CLOSED1','CLOSED2'])assert(!isAlert(html,name));assert.match(html,/Alerta: Cierre vencido/);assert.equal(JSON.stringify(input),before);
});
test('uses Madrid calendar day across midnight, month and year boundaries',()=>{
 assert(!isAlert(render([row('CLOSE','B - Negotiate','2026-11-30')],'2026-11-30T22:59:00Z'),'CLOSE'));
 assert(isAlert(render([row('CLOSE','B - Negotiate','2026-11-30')],'2026-11-30T23:00:00Z'),'CLOSE'));
 assert(isAlert(render([row('CLOSE','B - Negotiate','2026-12-31')],'2026-12-31T23:00:00Z'),'CLOSE'));
});
test('existing stage and amount alerts show their reasons, combine on a row, and do not invent zero for missing amounts',()=>{
 const html=render([row('G','G - Sales Ready','2026-12-31'),row('ZERO','B - Negotiate','2026-12-31',0),row('D','D - Draw up the solution','2026-11-30'),row('E','E - Analyze the needs','2026-11-30'),row('COMBINED','E - Analyze the needs','2026-11-27',0),row('UNKNOWN','B - Negotiate','2026-12-31',null)]);
 for(const name of ['G','ZERO','D','E','COMBINED'])assert(isAlert(html,name));assert(!isAlert(html,'UNKNOWN'));assert.match(html,/Alerta: Etapa G/);assert.match(html,/Etapa D\/E con cierre en el mes actual \/ Importe SaaS Booking a cero \/ Cierre vencido/);
});
