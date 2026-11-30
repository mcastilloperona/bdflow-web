const {test}=require('node:test'),assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),C=require('../core.js');
const source=fs.readFileSync(require.resolve('../app.js'),'utf8');
const row=(account,close_date,amount=100,stage='Closed Won',target_plan=C.TARGET)=>({account,opportunity:'Contrato',operation_id:account,stage,close_date,amount,amount_basis:'saas',target_plan});
function fixture(c,instant='2026-11-30T12:00:00Z'){
 const s={scope:C.REFORMA,filter:'all',search:'NO MATCH',reviews:[],followSort:'',followMonth:'2026-10',followStages:['B - Negotiate'],followMin:'900',followMax:'1000'};
 const code=source.slice(source.indexOf(' function follow(c)'),source.indexOf(' function history(c)'))+';({follow,followMonthWon})';
 const api=vm.runInNewContext(code,{s,C,esc:String,money:v=>v===null?'No disponible':String(v),fd:String,Date:class extends Date{constructor(...args){super(...(args.length?args:[instant]));}}});
 return {s,summary:today=>api.followMonthWon(c,today),render:()=>api.follow(c)};
}
test('month summary uses Salesforce closure and the selected snapshot, independently of table and year filters',()=>{
 const won=row('CURRENT','2026-11-27',123.45),zero=row('ZERO','2026-11-30',0),otherMonth=row('OCTOBER','2026-10-31',5000),open=row('OPEN','2026-11-20',999,'B - Negotiate'),lost=row('LOST','2026-11-20',999,'Closed Lost'),otherPlan=row('OTHER PLAN','2026-11-20',999,'Closed Won','2026-64-LATAM-Other'),extra=row('OTHER REFORMA','2026-11-20',76.55,'Closed Won','2026-72-LATAM-HN-VT-R.Laboral - T3 - 2000-4999');
 const c={current:[],currentAll:[won,zero,otherMonth,open,lost,otherPlan,extra],date:'2026-11-24',history:[row('HISTORY','2026-11-20',99999)]},f=fixture(c);
 const result=f.summary('2026-11-30');assert.equal(result.count,3);assert.equal(result.amount,200);assert.equal(result.missing,0);const html=f.render();assert.match(html,/Ganado este mes — noviembre de 2026/);assert.match(html,/<strong>200<\/strong>/);assert.match(html,/3 oportunidades ganadas/);assert.match(html,/No hay oportunidades con estos filtros/);
 f.s.scope=C.TARGET;assert.equal(f.summary('2026-11-30').count,2);assert.equal(f.summary('2026-11-30').amount,123.45);
});
test('future and missing close dates are excluded; no wins means zero and missing booking stays unavailable',()=>{
 const c={current:[],currentAll:[row('FUTURE','2026-11-30',900),row('MISSING DATE',null,800),row('DECEMBER','2026-12-01',700),row('UNKNOWN','2026-11-19',null)]},f=fixture(c);
 let result=f.summary('2026-11-20');assert.equal(result.count,1);assert.equal(result.amount,null);assert.equal(result.missing,1);c.currentAll=[];result=f.summary('2026-11-30');assert.equal(result.count,0);assert.equal(result.amount,0);assert.equal(result.missing,0);
 c.currentAll=[row('UNKNOWN','2026-11-19',null)];assert.match(f.render(),/No disponible/);assert.match(f.render(),/1 oportunidad ganada/);assert.match(f.render(),/1 sin importe SaaS Booking/);
});
test('month follows Madrid midnight and changes year automatically without changing the public version',()=>{
 const c={current:[],currentAll:[row('NOVEMBER','2026-11-30',100),row('DECEMBER','2026-12-01',200),row('JANUARY','2027-01-01',300)]};
 assert.match(fixture(c,'2026-11-30T22:59:00Z').render(),/<strong>100<\/strong>/);const december=fixture(c,'2026-11-30T23:00:00Z').render();assert.match(december,/Ganado este mes — diciembre de 2026/);assert.match(december,/<strong>200<\/strong>/);const january=fixture(c,'2026-12-31T23:00:00Z').render();assert.match(january,/Ganado este mes — enero de 2027/);assert.match(january,/<strong>300<\/strong>/);
 const html=fs.readFileSync(require.resolve('../../../BDFlow.html'),'utf8');assert.match(html,/<title>BDFlow Ver\. 5\.2\.7<\/title>/);assert.match(html,/app\.js\?v=5\.2\.7-monthly-won/);
});
