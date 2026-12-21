// Annual exports use the same reporting dates as PowerPoint, independent of active filters.
async function annualExcel(year, records=reportingRows()){
 const files={...annualTemplate},zip=new DeckZip(),letters='ABCDEFGHIJKL'
 const rows=records.filter(r=>r.date.slice(0,4)===year).sort((a,b)=>a.date.localeCompare(b.date))
 const cell=(v,style=0,formula='')=>({v,style,formula})
 const date=d=>!d?cell(null):cell(+day(d.length===7?d+'-01':d)/86400000+25569,d.length===7?9:2)
 const status=s=>cell(s,s==='Done'?4:5)
 function line(n,cells,height=22){
  return '<row r="'+n+'" ht="'+height+'" customHeight="1">'+cells.map(({v,style,formula},j)=>{
   const start='<c r="'+letters[j]+n+'" s="'+annualStyles[style]+'"'
   if(v==null&&!formula)return start+'/>'
   if(typeof v==='string'&&!formula)return start+' t="inlineStr"><is><t xml:space="preserve">'+xml(v)+'</t></is></c>'
   return start+'>'+(formula?'<f>'+xml(formula)+'</f>':'')+'<v>'+xml(v)+'</v></c>'
  }).join('')+'</row>'
 }
 const names=['Live Translation','Document Translation','Document Approvals','Document Creation']
 const refs=[]
 for(const [index,type] of categoryOrder.entries()){
  const items=subset(rows,type),end=4+Math.max(items.length,1),last=end+1
  const range=col=>"'"+names[index]+"'!$"+col+"$5:$"+col+"$"+end
  refs.push(range)
  let body=''
  items.forEach((r,j)=>{
   const n=j+5,fields=[cell(j+1)],number=v=>cell(v,3),text=v=>cell(v||'',1)
   if(type===0)fields.push(text(r.name),text(r.info),date(r.date),number(r.amount),text(r.notes))
   if(type===1){
    const age=r.end&&r.target?(day(r.end)-day(r.target))/86400000:null
    fields.push(text(r.name),date(r.start),date(r.target),date(r.end),cell(age,0,age==null?'':'E'+n+'-D'+n),number(r.amount),status(r.status),text(r.info),text(r.notes),date(r.date))
   }
   if(type===3)fields.push(date(r.date),number(r.approved),number(r.ongoing),cell(r.approved+r.ongoing,8,'C'+n+'+D'+n))
   if(type===2)fields.push(text(r.name),status(r.status),text(r.info),date(r.date),text(r.reportIndex!=null?'Reporting date • '+(r.notes||''):r.notes))
   const widths=[[7,48,18,16,14,26],[6,38,15,15,15,10,13,13,24,18,15],[9,24,24,24,24],[7,42,14,32,17,20]][index]
   const lines=Math.max(1,...fields.map(({v},k)=>typeof v==='string'?v.split('\n').reduce((a,t)=>a+Math.max(1,Math.ceil(t.replace(/[^\x00-\x7f]/g,'xx').length/widths[k])),0):1))
   body+=line(n,fields,Math.min(400,lines*16+7))
  })
  const cols=['F','K','E','F'][index],total=Array.from({length:letters.indexOf(cols)+1},()=>cell(null,6))
  const add=(col,v)=>{total[letters.indexOf(col)]=cell(v,7,'SUM('+col+'5:'+col+end+')')}
  total[1]=cell('Total',6)
  if(type<2)add(type===0?'E':'G',sum(items,type))
  if(type===3){add('C',items.reduce((s,r)=>s+r.approved,0));add('D',items.reduce((s,r)=>s+r.ongoing,0));add('E',sum(items,3))}
  if(type===2){total[1]=cell('Total documents',6);total[2]=cell(items.length,7,'COUNTA(B5:B'+end+')')}
  if(!items.length)body+=line(5,[cell(null),cell(null)])
  body+=line(last,total,26)
  const path='xl/worksheets/sheet'+(index+2)+'.xml'
  files[path]=files[path].replace('A1:'+cols+'15','A1:'+cols+last).replace('A4:'+cols+'5','A4:'+cols+end).replace('@ROWS@',()=>body)
  const old="'"+names[index]+"'!$A$4:$"+cols+'$5'
  files['xl/workbook.xml']=files['xl/workbook.xml'].replace(old,()=>old.slice(0,-1)+end)
 }
 const months=Array.from({length:12},(_,i)=>rows.filter(r=>+r.date.slice(5,7)===i+1))
 const values=months.map(a=>{
  const ap=subset(a,3),cr=subset(a,2)
  return [sum(a,0),sum(a,1),ap.reduce((s,r)=>s+r.approved,0),ap.reduce((s,r)=>s+r.ongoing,0),sum(a,3),done(cr),cr.length-done(cr),cr.length,subset(a,1).length]
 })
 const latest=months.reduce((last,a,i)=>a.length?i:last,-1)
 const average=[0,1].map(i=>values.reduce((s,row)=>s+row[i],0)/Math.max(1,values.filter(row=>row[i]>0).length))
 let body=''
 const monthsText='Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split(' ')
 values.forEach((a,i)=>{
  const n=i+28
  function aggregate(index,col,status){
   const ref=refs[index],d=ref(['D','K','B','E'][index])
   const args=d+',">="&DATE('+year+','+(i+1)+',1),'+d+',"<"&DATE('+year+','+(i+2)+',1)'
   return col?'SUMIFS('+ref(col)+','+args+')':'COUNTIFS('+args+(status?','+ref('C')+',"'+status+'"':'')+')'
  }
  const formulas=[aggregate(0,'E'),aggregate(1,'G'),aggregate(2,'C'),aggregate(2,'D'),'D'+n+'+E'+n,aggregate(3,null,'Done'),aggregate(3,null,'Ongoing'),'G'+n+'+H'+n,aggregate(1)]
  body+=line(n,[cell(monthsText[i],i===latest?5:6),...a.map((v,j)=>cell(v,i%2?8:3,formulas[j])),...average.map((v,k)=>cell(v,10,'IFERROR(AVERAGEIF('+letters[k+1]+'28:'+letters[k+1]+'39,">0"),0)'))],19)
 })
 body+=line(40,[cell('Total',6),...values[0].map((_,i)=>cell(values.reduce((s,a)=>s+a[i],0),7,'SUM('+letters[i+1]+'28:'+letters[i+1]+'39)'))],25)
 const missing=rows.filter(r=>r.type===1&&r.amount==null).length
 files['xl/worksheets/sheet1.xml']=files['xl/worksheets/sheet1.xml'].replace('A1:L28','A1:L40').replace('@NOTE@','Averages use months with positive output. '+(missing?missing+' translations have no word count.':'')).replace('@ROWS@',()=>body)
 for(let i=0;i<4;i++){
  const key='xl/charts/chart'+(i+1)+'.xml'
  // Point formatting marks the latest recorded month in each chart.
  if(latest>=0)files[key]=files[key].replace(/<c:barChart>.*?<\/c:barChart>/g,bars=>bars.replace(/<c:ser>.*?<\/c:ser>/g,ser=>{
   const fill=ser.includes('A1A8B4')?'A1A8B4':'4573BE'
   const point='<c:dPt><c:idx val="'+latest+'"/><c:spPr><a:solidFill><a:srgbClr val="'+fill+'"/></a:solidFill><a:ln w="16000"><a:solidFill><a:srgbClr val="E69A21"/></a:solidFill></a:ln></c:spPr></c:dPt>'
   return ser.replace('<c:dLbls>',point+'<c:dLbls>')
  }))
  let series=0
  files[key]=files[key].replace(/<c:numCache>.*?<\/c:numCache>/g,cache=>{
   const j=series++;let k=0
   return cache.replace(/<c:v>.*?<\/c:v>/g,()=>'<c:v>'+(i<2&&j===1?average[i]:values[k++][[0,1,2,5][i]+j])+'</c:v>')
  })
 }
 for(const [path,data] of Object.entries(files))zip.file(path,path.startsWith('xl/worksheets/')?data.replace('@YEAR@',year):data)
 return (await zip.generateAsync({type:'blob'})).slice(0,undefined,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
}

$('#excel').onclick=()=>{
 const data=reportingRows(),years=[...new Set(data.map(r=>r.date.slice(0,4)))].sort().reverse()
 if(!years.length)return modal('Annual Excel report','<p>Add a work entry to export a report.</p>')
 modal('Annual Excel report','<form id="excelForm"><label>Reporting year<select id="excelYear">'+years.map(y=>'<option '+(anchor.startsWith(y)?'selected':'')+'>'+html(y)+'</option>').join('')+'</select></label><p id="excelSummary"></p><p>Includes all recorded work for the year, even when filters are active. The workbook contains a summary and four category sheets.</p><button class="primary">Download .xlsx</button></form>')
 const select=$('#excelYear'),form=$('#excelForm'),button=form.querySelector('button')
 function refresh(){
  const a=data.filter(r=>r.date.startsWith(select.value))
  $('#excelSummary').textContent=num(sum(a,0))+' minutes · '+num(sum(a,1))+' words · '+num(sum(a,3))+' approvals · '+num(subset(a,2).length)+' documents'
 }
 select.onchange=refresh;refresh()
 form.onsubmit=async e=>{
  e.preventDefault()
  const year=select.value
  button.disabled=true
  try{download('Worklog-'+year+'.xlsx',await annualExcel(year,data));dialog.close()}
  catch(err){console.error(err);button.disabled=false;button.textContent='Export failed. Retry'}
 }
}
