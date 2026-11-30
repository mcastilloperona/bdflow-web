(function(root,factory){if(typeof module==='object'&&module.exports)module.exports=factory(require('./core.js'));else root.ReformaFollow=factory(root.ReformaCore);})(typeof globalThis!=='undefined'?globalThis:this,function(C){
 'use strict';
 async function workbook(rows,ExcelJS,logoBytes,context){
  const book=new ExcelJS.Workbook();book.creator='BDFlow';book.company='Cegid';book.title='Seguimiento Reforma Laboral México';
  const sh=book.addWorksheet('Seguimiento'),navy='FF123E69';
  sh.columns=[{width:30},{width:55},{width:30},{width:22},{width:19},{width:32},{width:36},{width:65},{width:70},{width:45}];
  sh.views=[{showGridLines:false,state:'frozen',xSplit:1,ySplit:8}];
  if(logoBytes){const logo=book.addImage({buffer:logoBytes,extension:'png'});sh.addImage(logo,{tl:{col:0,row:0},ext:{width:145,height:60}});}
  sh.mergeCells('C2:J2');sh.getCell('C2').value='Seguimiento Reforma Laboral México';sh.getCell('C2').font={name:'Inter',size:16,bold:true,color:{argb:navy}};
  sh.mergeCells('C3:J3');sh.getCell('C3').value='Listado: '+context.reportDate.split('-').reverse().join('/')+'   Exportado: '+context.today.split('-').reverse().join('/');
  sh.mergeCells('A5:J5');sh.getCell('A5').value=context.scopeLabel;
  sh.mergeCells('A6:J6');sh.getCell('A6').value=context.filtersLabel;
  sh.mergeCells('A7:J7');const known=rows.map(C.saas).filter(v=>v!==null);sh.getCell('A7').value=rows.length+' oportunidades   SaaS Booking conocido: '+known.reduce((sum,v)=>sum+v,0).toLocaleString('es-ES',{minimumFractionDigits:2,maximumFractionDigits:2})+' €'+(known.length<rows.length?'   '+(rows.length-known.length)+' sin importe':'');
  for(const cell of ['C3','A5','A6','A7']){sh.getCell(cell).font={name:'Inter',size:11,color:{argb:navy}};sh.getCell(cell).alignment={wrapText:true,vertical:'middle'};}
  sh.getRow(5).height=26;sh.getRow(6).height=54;sh.getRow(7).height=26;
  sh.getRow(8).values=['Cuenta','Oportunidad','Etapa Salesforce','SaaS Booking (EUR)','Cierre Salesforce','Propietario','Última revisión','Seguimiento Salesforce','Observaciones','Alertas'];sh.getRow(8).height=30;
  sh.getRow(8).eachCell(c=>{c.font={name:'Inter',size:11,bold:true,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:navy}};c.alignment={wrapText:true,vertical:'middle'};});
  rows.forEach((r,i)=>{const row=sh.getRow(i+9),alert=(r.alerts||[]).join(' / ');row.values=[r.account,r.opportunity,r.stage,C.saas(r),r.close_date?new Date(r.close_date+'T00:00:00Z'):null,r.owner||null,r.diagnosis||'Sin revisión',r.next_step||null,r.observation||null,alert||null];
   row.height=Math.min(409,Math.max(40,...[r.opportunity,r.next_step,r.observation,alert].map(text=>String(text||'').split('\n').reduce((sum,line)=>sum+Math.max(1,Math.ceil(line.length/55)),0)*15)));
   for(let col=1;col<=10;col++){const cell=row.getCell(col);cell.font={name:'Inter',size:11,color:{argb:alert?'FF9F1239':navy}};cell.alignment={wrapText:true,vertical:'top'};if(alert||i%2===0)cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:alert?'FFFFF1F2':'FFF3F6FB'}};}
   row.getCell(4).numFmt='#,##0.00 "€"';row.getCell(5).numFmt='dd/mm/yyyy';
  });
  sh.autoFilter={from:{row:8,column:1},to:{row:8+rows.length,column:10}};
  sh.pageSetup={orientation:'landscape',paperSize:9,fitToPage:true,fitToWidth:1,fitToHeight:0,printTitlesRow:'8:8'};
  return book.xlsx.writeBuffer();
 }
 return {workbook};
});
