// The supplied presentation provides the layout, table styles and artwork.
// Each chart gets a self-contained workbook so Edit Data works away from the source PC.
const xml=s=>html(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'')
const relns='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rels=content=>'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+content+'</Relationships>'
const rel=(id,type,path)=>'<Relationship Id="rId'+id+'" Type="'+relns+'/'+type+'" Target="'+path+'"/>'
async function workbook(data,averageCount=0){
 const book=new DeckZip(),ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
 book.file('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
 book.file('_rels/.rels',rels(rel(1,'officeDocument','xl/workbook.xml')))
 book.file('xl/workbook.xml','<workbook xmlns="'+ns+'" xmlns:r="'+relns+'"><sheets><sheet name="Report" sheetId="1" r:id="rId1"/></sheets></workbook>')
 book.file('xl/_rels/workbook.xml.rels',rels(rel(1,'worksheet','worksheets/sheet1.xml')))
 book.file('xl/worksheets/sheet1.xml','<worksheet xmlns="'+ns+'"><cols><col min="1" max="3" width="19" customWidth="1"/></cols><sheetData>'+data.map((row,i)=>'<row r="'+(i+1)+'">'+row.map((v,j)=>v==null?'':'<c r="'+'ABC'[j]+(i+1)+'" '+(typeof v==='number'?'>'+(j===2&&averageCount?'<f>AVERAGE($B$2:$B$'+(averageCount+1)+')</f>':'')+'<v>'+v+'</v>':'t="inlineStr"><is><t>'+xml(v)+'</t></is>')+'</c>').join('')+'</row>').join('')+'</sheetData></worksheet>')
 return book.generateAsync({type:'base64'})
}
function ref(tag,col,values){
 const type=tag==='cat'?'str':'num'
 return '<c:'+tag+'><c:'+type+'Ref><c:f>Report!$'+col+'$2:$'+col+'$'+(values.length+1)+'</c:f><c:'+type+'Cache>'+(tag==='val'?'<c:formatCode>#,##0</c:formatCode>':'')+'<c:ptCount val="'+values.length+'"/>'+values.map((v,i)=>v==null?'':'<c:pt idx="'+i+'"><c:v>'+xml(v)+'</c:v></c:pt>').join('')+'</c:'+type+'Cache></c:'+type+'Ref></c:'+tag+'>'
}
// Use the column chart axes so the average stays aligned when the chart is edited.
function addAverage(chart,table,headings,count,monthly){
 if(!count)return chart
 const average=table.slice(0,count).reduce((sum,r)=>sum+r[1],0)/count
 const label='Average'
 // Place one value above the line where there is room between columns.
 const point=table.reduce((best,row,i)=>monthly&&table.length>4&&(i===0||i===table.length-1)?best:row[1]<=table[best][1]?i:best,monthly&&table.length>4?1:0)
 const format=(monthly&&table.length>7?'#,##0':'&quot;Avg &quot;#,##0')+(Number.isInteger(average)?'':'.0')
 const valueLabel='<c:dLbls><c:dLbl><c:idx val="'+point+'"/><c:numFmt formatCode="'+format+'" sourceLinked="0"/><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="'+(monthly?820:950)+'" b="1"><a:solidFill><a:srgbClr val="B04412"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr><c:dLblPos val="t"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
 const axes=chart.match(/<c:axId val="\d+"\/>/g).slice(0,2).join('')
 const marker=table.length===1?'<c:marker><c:symbol val="dash"/><c:size val="28"/><c:spPr><a:solidFill><a:srgbClr val="D35418"/></a:solidFill></c:spPr></c:marker>':'<c:marker><c:symbol val="none"/></c:marker>'
 const series='<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>'+xml(label)+'</c:v></c:tx><c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="D35418"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr>'+marker+valueLabel+ref('cat','A',table.map(r=>r[0]))+ref('val','C',table.map(()=>average))+'<c:smooth val="0"/></c:ser><c:marker val="'+(table.length===1?1:0)+'"/><c:smooth val="0"/>'+axes+'</c:lineChart>'
 headings.push('Average')
 for(const row of table)row.push(average)
 return chart.replace('<c:legendPos val="t"/>','<c:legendPos val="t"/><c:legendEntry><c:idx val="1"/><c:delete val="1"/></c:legendEntry>').replace('</c:barChart>',()=>'</c:barChart>'+series)
}
function monthEnd(d){
 return iso(new Date(Date.UTC(+d.slice(0,4),+d.slice(5,7),0)))
}
function selectedDates(){
 const [start,end]=bounds()
 return [start,mode===1?monthEnd(start):end]
}
// A short export compares weeks, but the detail tables retain the exact selection.
function compareWeeks(all,list,from,to,detail){
 const start=sunday(from)
 const current=weekNumber(start)-1
 const first=shift(start,-7*current)
 const buckets=[]
 for(let index=0;index<5;index++){
  const d=shift(first,index*7),end=shift(d,6)
  if(d.slice(0,7)!==first.slice(0,7))break
  let items=index<current?all.filter(r=>r.bucket.length===10&&r.bucket>=d&&r.bucket<=end):index===current?list:[]
  if(detail&&index<current)items=visible(items)
  buckets.push(['W'+(index+1),items])
 }
 return {buckets,highlight:current,week:current+1}
}
function weekBox(id,x,y,width,height){
 const u=n=>Math.round(n*914400)
 return '<p:sp><p:nvSpPr><p:cNvPr id="'+id+'" name="Period highlight '+id+'"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="'+u(x)+'" y="'+u(y)+'"/><a:ext cx="'+u(width)+'" cy="'+u(height)+'"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFE67B"><a:alpha val="24000"/></a:srgbClr></a:solidFill><a:ln w="16500"><a:solidFill><a:srgbClr val="E22C27"/></a:solidFill></a:ln></p:spPr></p:sp>'
}
function resolveReport([from,to],choice='auto'){
 if(choice!=='auto')return choice
 const days=1+(day(to)-day(from))/86400000
 if(days<=7)return 'weekly'
 if(days<=31)return 'monthly'
 if(from.endsWith('-01-01')&&to===from.slice(0,4)+'-12-31')return 'yearly'
 return null
}
function gather(match=false,range=selectedDates(),detail=false,choice='auto'){
 const format=resolveReport(range,choice)
 if(!format)throw Error('Choose a report format for this date range.')
 const [from,to]=range
 const all=reportingRows().filter(r=>!match||r.date!=='2026-11-30').map(r=>{
  let bucket=r.date
  if(match&&r.id==='1-183'&&bucket==='2026-12-09')bucket='2026-12-06'
  return {...r,bucket}
 })
 const fullMonth=d=>from<=d+'-01'&&to>=monthEnd(d)
 const within=r=>r.bucket.length===7?fullMonth(r.bucket):r.bucket>=from&&r.bucket<=to
 let list=all.filter(within)
 if(detail)list=visible(list)
 const excluded=all.filter(r=>r.bucket.length===7&&r.bucket>=from.slice(0,7)&&r.bucket<=to.slice(0,7)&&!fullMonth(r.bucket)).length
 const monthly=format==='monthly'
 if(format==='weekly'){
  if(sunday(from)===sunday(to)||match)return {list,excluded,step:'week',...compareWeeks(all,list,match?shift(from,6):from,to,detail)}
  // A manual date range can cover several Sunday–Saturday weeks.
  const buckets=[]
  const last=sunday(to),first=sunday(from)
  const split=first.slice(0,7)!==last.slice(0,7)
  const base=(day(last)-day(first))/86400000>63?last:first
  const start=shift(base,-7*(weekNumber(base)-1))
  for(let d=start;d<=last;d=shift(d,7)){
   const end=shift(d,6)
   let items=(d<first?all:list).filter(r=>r.bucket>=d&&r.bucket<=end)
   if(d<first&&detail)items=visible(items)
   buckets.push([(split?fmt(d,{month:'short',year:first.slice(0,4)!==last.slice(0,4)?'2-digit':undefined})+' ':'')+'W'+weekNumber(d),items])
  }
  const highlight=buckets.length-1
  for(let d=shift(last,7);d.slice(0,7)===last.slice(0,7);d=shift(d,7))buckets.push([(split?fmt(d,{month:'short'})+' ':'')+'W'+weekNumber(d),[]])
  if(list.some(r=>r.bucket.length===7))buckets.push(['Month only',list.filter(r=>r.bucket.length===7)])
  return {list,excluded,buckets,step:'week',week:weekNumber(last),highlight}
 }
 let data=list,start=from.slice(0,7)+'-01'
 if(monthly){
  // Add complete earlier months for comparison, keeping partial months within the cutoff.
  let previous=all.filter(r=>r.bucket.slice(0,4)===from.slice(0,4)&&r.bucket.slice(0,7)<from.slice(0,7))
  if(detail)previous=visible(previous)
  data=previous.concat(list)
  for(const r of previous)if(r.bucket.slice(0,7)<start.slice(0,7))start=r.bucket.slice(0,7)+'-01'
 }
 const buckets=[],crossYear=start.slice(0,4)!==to.slice(0,4)
 const step=!monthly&&Number(to.slice(0,4))-Number(from.slice(0,4))>=2?'year':'month'
 while(start<=to){
  const prefix=start.slice(0,step==='year'?4:7)
  const label=step==='year'?prefix:fmt(start,{month:'short',year:crossYear?'2-digit':undefined})
  buckets.push([label,data.filter(r=>r.bucket.startsWith(prefix))])
  const end=step==='year'?prefix+'-12-31':monthEnd(start)
  if(end>=to)break
  start=shift(end,1)
 }
 return {list,buckets,excluded,step,monthly}
}
const shortDate=d=>d?d.split('-').reverse().join('-'):'–'
const categoryTitles=['Live Translation','Document Translation','Document Creation','Document Approvals']
const categoryOrder=[0,1,3,2]
const approvalTable=[
 formats[2][0].replace('id="6" name="Table 5"','id="9" name="Approval counts"').replace(/<a:gridCol w="\d+"/g,'<a:gridCol w="2802591"'),
 formats[2][1].replace('>No<','>Date<').replace('>Document Name<','>Approved<').replace('>Status<','>Ongoing<').replace('>Progress<','>Total approvals<'),
 formats[2][2].replaceAll('FFEB9C','FFFFFF').replaceAll('9C6500','000000'),''
]
function totalRow(type,items,label){
 const cells=formats[0][3].match(/<a:tc>.*?<\/a:tc>/g)
 const blank=cells[0], text=v=>cells[3].replace('>Total<','>'+xml(v)+'<').replace(/sz="\d+"/g,'sz="1000"')
 const value=cells[4].replace('__SUM__',num(sum(items,type))).replace(/sz="\d+"/g,'sz="1000"')
 const parts=type===0?[blank,blank,cells[2],text(label),value]:
  type===1?[blank,blank,blank,blank,cells[2],text(label),value,blank,blank]:
  type===2?[blank,text(done(items)+' done · '+(items.length-done(items))+' ongoing'),text(label),value]:
  [text(label),...['approved','ongoing'].map(k=>text(num(items.reduce((n,r)=>n+r[k],0)))),value]
 return '<a:tr h="256032">'+parts.join('')+'</a:tr>'
}
function monthlyText(id,title,value,x,y,w,h,size){
 const units=n=>Math.round(n*914400)
 const lines=[title,...value.split(/\n/).map(t=>t.trim()).filter(Boolean)]
 const paras=lines.map((line,i)=>'<a:p><a:pPr><a:spcAft><a:spcPts val="450"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="'+size+'" b="'+(i?0:1)+'"><a:solidFill><a:srgbClr val="'+(i?'222222':'083C92')+'"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>'+xml(line)+'</a:t></a:r></a:p>').join('')
 return '<p:sp><p:nvSpPr><p:cNvPr id="'+id+'" name="'+title+'"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="'+units(x)+'" y="'+units(y)+'"/><a:ext cx="'+units(w)+'" cy="'+units(h)+'"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr><a:lstStyle/>'+paras+'</p:txBody></p:sp>'
}
function pagesFor(list,monthly=false,others=''){
 let pages=[],content='',y=1.15
 for(const i of monthly?[0,1,2,3]:categoryOrder){
  const startPage=pages.length
  const flush=()=>{if(content)pages.push({type:i,body:content,bottom:y,page:pages.length-startPage+1});content='';y=1.15}
  let a=subset(list,i)
  if(!a.length)continue
  const [frame,head,row,foot]=i===3?approvalTable:formats[i],hh=[.42,.39,.26,.29][i],widths=[[5,76,19,14,12],[4,33,11,11,11,8,12,11,27],[4,59,10,60],[20,20,20,20]][i]
  let pos=0
  const colWidths=[.39,3.07,1.1,1.1,1.1,.75,1.05,1.07,2.63]
  let col=0
  const tableFrame=i===1?frame.replace(/<a:gridCol w="\d+"/g,()=>'<a:gridCol w="'+Math.round(colWidths[col++]*914400)+'"'):frame
  while(pos<a.length){
   const begin=pos
   let body='',height=hh
   while(pos<a.length){
    if(body&&i===2&&a.length-pos===3&&height>4.45)break
    let r=a[pos],age=r.end&&r.target?Math.round((day(r.end)-day(r.target))/86400000):'–'
    let values=i===3?[shortDate(r.date),num(r.approved),num(r.ongoing),num(r.amount)]:i===0?[pos+1,r.name,r.info||'–',shortDate(r.date),num(r.amount)]:i===1?[pos+1,r.name,shortDate(r.start),shortDate(r.target),shortDate(r.end),age,r.amount==null?'–':num(r.amount),r.status,r.info||'–']:[pos+1,r.name,r.status,r.info||'–']
    const capacity=monthly&&i===1?[4,47,12,12,12,9,12,12,40]:widths
    let lines=Math.max(...values.map((v,k)=>String(v).split('\n').reduce((n,t)=>n+Math.max(1,Math.ceil(t.replace(/[^\x00-\x7f]/g,'xx').length/capacity[k])),0)))
    let h=monthly?Math.min(4.8,lines*[.168,.125,.184,.19][i]+.022):Math.min(4.8,lines*[.195,.205,.2,.22][i]+.04)
    if(y+height+h+(begin&&pos===a.length-1?.56:.28)>6.93)break
    let k=0
    let tr=row.replace(/<a:tr h="\d+"/,'<a:tr h="'+Math.round(h*914400)+'"').replaceAll('__VALUE__',()=>xml(values[k++]))
    if(i===1&&r.status==='Ongoing')tr=tr.replaceAll('C6EFCE','FFEB9C').replaceAll('006100','9C6500')
    if(i===2&&r.status==='Done')tr=tr.replaceAll('FFEB9C','C6EFCE').replaceAll('9C6500','006100')
    if(monthly)tr=tr.replace(/sz="\d+"/g,'sz="'+[920,760,960,960][i]+'"')
    body+=tr;height+=h;pos++
   }
   if(!body){flush();continue}
   body+=totalRow(i,a.slice(begin,pos),begin||pos<a.length?'Subtotal':'Total')
   height+=.28
   if(begin&&pos===a.length){body+=totalRow(i,a,'Total');height+=.28}
   content+=tableFrame.replace(/<a:off x="(\d+)" y="\d+"/,'<a:off x="$1" y="'+Math.round(y*914400)+'"').replace(/<a:ext cx="(\d+)" cy="\d+"/,'<a:ext cx="$1" cy="'+Math.round(height*914400)+'"').replace('__ROWS__',()=>head+body)
   y+=height+.19
   if(pos<a.length)flush()
  }
  flush()
  for(const page of pages.slice(startPage))page.total=pages.length-startPage
 }
 if(monthly&&others){
  let page=pages.filter(p=>p.type===2).pop()
  if(!page||page.bottom>5.05){
   const prev=pages.filter(p=>p.type===2)
   page={type:2,body:'',bottom:1.23,page:prev.length+1,total:prev.length+1}
   prev.forEach(p=>p.total=page.total)
   const ix=pages.findIndex(p=>p.type===3)
   pages.splice(ix<0?pages.length:ix,0,page)
  }
  page.body+=monthlyText(786,'Others',others,.39,page.bottom,12.5,6.96-page.bottom,1300)
 }
 return pages
}
async function exportSlides(match,detail,include,range=selectedDates(),notes='',others='',choice='auto'){
 const {list,buckets,highlight,week,monthly}=gather(match,range,detail,choice)
 const zip=new DeckZip(),files={...baseDeck},pages=include?pagesFor(list,monthly,others):[]

 const pres='ppt/presentation.xml',pr='ppt/_rels/presentation.xml.rels',ct='[Content_Types].xml'
 let ids='',links='',types='',count=0
 function slide(t,r){
  let n=++count
  files['ppt/slides/slide'+n+'.xml']=t
  files['ppt/slides/_rels/slide'+n+'.xml.rels']=r
  ids+='<p:sldId id="'+(255+n)+'" r:id="rId'+(100+n)+'"/>'
  links+=rel(100+n,'slide','slides/slide'+n+'.xml')
  types+='<Override PartName="/ppt/slides/slide'+n+'.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
 }
 for(let n of Object.keys(files))if(n.startsWith('ppt/slides/'))delete files[n]
 const weekly=highlight!==undefined,active=weekly||monthly?categoryOrder:categoryOrder.filter(i=>i>=2||subset(list,i).length)
 let overlays=''
 const boxes=new Map()
 const chartNum=type=>categoryOrder.indexOf(type)+1
 let overview=baseDeck['ppt/slides/slide2.xml']
 let linksOverview=baseDeck['ppt/slides/_rels/slide2.xml.rels']
 if(monthly){
  overview=overview.replace('4.1. SUMMARY','13.1. SUMMARY')
  if(notes)overlays+=monthlyText(801,'Notes',notes,11.54,1.2,1.73,5.69,1010)
 }
 const emu=v=>Math.round(v*914400)
 overview=overview.replace(/<p:graphicFrame>.*?<\/p:graphicFrame>/gs,frame=>{
  const type=categoryOrder[Number(frame.match(/r:id="rId(\d+)"/)[1])-4]
  const index=active.indexOf(type)
  if(index<0)return ''
  const stacked=active.length===2
  const full=active.length===1||stacked||active.length===3&&index===2
  const w=monthly&&notes?5.61:full?10.7:6.1,h=active.length===1?5.15:2.82
  const x=monthly&&notes ? .1+index%2*5.69:full?(13.333-w)/2:index%2?6.85:.38
  const y=active.length===1?1.34:1.08+(stacked?index:Math.floor(index/2))*2.96
  boxes.set(type,{x,y,w,h,index})
  return frame.replace(/<a:off [^>]*\/>/,'<a:off x="'+emu(x)+'" y="'+emu(y)+'"/>').replace(/<a:ext cx="[^>]*\/>/,'<a:ext cx="'+emu(w)+'" cy="'+emu(h)+'"/>')
 })
 for(const type of categoryOrder){
  const i=chartNum(type),key='ppt/charts/chart'+i+'.xml'
  if(!active.includes(type)){
   delete files[key];delete files['ppt/charts/_rels/chart'+i+'.xml.rels']
   linksOverview=linksOverview.replace(/<Relationship [^>]*\/>/g,r=>r.includes('chart'+i+'.xml"')?'':r)
   files[ct]=files[ct].replace(/<Override [^>]*\/>/g,r=>r.includes('chart'+i+'.xml"')?'':r)
   continue
  }
  const headings=[['Period','Minutes'],['Period','Word Count'],['Period','Done','Ongoing'],['Period','Approved','Ongoing']][type]
  const emptyCreation=type===2&&!subset(list,type).length
  const data=[]
  for(const [label,entries] of buckets){
   const items=subset(entries,type)
   if(!weekly&&!monthly&&!items.length&&type!==3&&!(emptyCreation&&label!=='Month only'))continue
   if(!weekly&&label==='Month only'&&type!==2)continue
   const values=type===3?['approved','ongoing'].map(k=>items.reduce((s,r)=>s+r[k],0)):type===2?[done(items),items.length-done(items)]:[sum(items,type)]
   if(match&&weekly&&type===3&&!detail&&items.length===0&&['W1','W2'].includes(label)&&Number(label.slice(-1))<=week){
    values[0]=label==='W1'?2:5
   }
   data.push([label,...values])
  }
  if(monthly)files[key]=files[key].replace(/sz="(900|1000)"/g,data.length>=9?'sz="730"':'sz="830"')
  let j=0
  const {x,y,w,h,index}=boxes.get(type)
  const column=w*.88/data.length
  // Weekly charts include future slots. Other charts can end with an undated group.
  const k=weekly?highlight:data.length-1-(data.length>1&&data[data.length-1][0]==='Month only'?1:0)
  if(k>=0&&k<data.length)overlays+=weekBox(900+100*index+k,x+w*.105+k*column+column*.04,y+h*.25,column*.92,h*.72)
  const plot='<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="factor"/><c:hMode val="factor"/><c:x val="0.105"/><c:y val="0.30"/><c:w val="0.88"/><c:h val="0.56"/></c:manualLayout></c:layout>'
  files[key]=files[key].replace('<c:layout/>',plot)
  if(weekly||monthly){
   files[key]=files[key].replace('<c:v>Done</c:v>','<c:v>Approved</c:v>')
   if(i===4)headings[1]='Approved'
  }else{
  files[key]=files[key].replace(/<a:t>[^<]*<\/a:t>/,'<a:t>'+xml(categoryTitles[type])+'</a:t>')
  files[key]=files[key].replace(/<c:title>.*?<\/c:title>/s,t=>t.replaceAll('b="0"','b="1"').replaceAll('757575','083C92').replace(/sz="\d+"/g,active.length<=2?'sz="1700"':'sz="1350"'))

  files[key]=files[key].replaceAll('<c:dLbls><c:spPr>', '<c:dLbls><c:numFmt formatCode="#,##0;-#,##0;;" sourceLinked="0"/><c:spPr>')
  if(i===2&&data.length>8)files[key]=files[key].replaceAll('sz="900"','sz="800"').replaceAll('sz="1000"','sz="800"')
  }
  files[key]=files[key].replaceAll('__DATA__',()=>{j++;return ref('cat','A',data.map(r=>r[0]))+ref('val','ABC'[j],data.map(r=>r[j]))})
  const averageCount=type<2?(weekly?highlight+1:data.length):0
  if(averageCount)files[key]=addAverage(files[key],data,headings,averageCount,monthly)
  if(type>=2&&!data.some(r=>r[1]||r[2])){
   files[key]=files[key].replaceAll('<c:showVal val="1"/>','<c:showVal val="0"/>').replace(/(<c:valAx>.*?<c:orientation val="minMax"\/>)/,'$1<c:max val="5"/><c:min val="0"/>')
  }
  zip.file('ppt/embeddings/data'+i+'.xlsx',await workbook([headings,...data],averageCount),{base64:true})
 }
 const cover=baseDeck['ppt/slides/slide1.xml']
 slide(monthly?cover.replace('4. SUPPORT','13. SUPPORT'):cover,baseDeck['ppt/slides/_rels/slide1.xml.rels'])
 slide(overview.replace('</p:spTree>',overlays+'</p:spTree>'),linksOverview)
 for(const {body,type,page,total} of pages){
  const title=monthly?['13.2. Live Translation','13.3.'+page+' Document Translation','13.4. Document Creation & Others','13.5. Document Approvals'][type]+(total>1?' ('+page+' out of '+total+')':''):'4.'+(categoryOrder.filter(i=>subset(list,i).length).indexOf(type)+2)+'. '+categoryTitles[type]+' ('+page+' out of '+total+')'
  const layout=baseDeck['ppt/slides/slide3.xml'].replace(/<a:t>4\.2\. Live .*?<\/a:t>(?:<\/a:r><a:r>.*?<\/a:t>)*/s,()=>'<a:t>'+xml(title)+'</a:t>')
  slide(layout.replace('</p:spTree>',()=>body+'</p:spTree>'),baseDeck['ppt/slides/_rels/slide3.xml.rels'])
 }
 files[pres]=files[pres].replace(/<p:sldIdLst>.*?<\/p:sldIdLst>/,'<p:sldIdLst>'+ids+'</p:sldIdLst>')
 files[pr]=files[pr].replace(/<Relationship [^>]*Type="[^"]+\/slide"[^>]*\/>/g,'').replace('</Relationships>',links+'</Relationships>')
 files[ct]=files[ct].replace(/<Override PartName="\/ppt\/slides\/[^>]*\/>/g,'').replace('</Types>',types+'</Types>')
 files['docProps/app.xml']=files['docProps/app.xml'].replace('__COUNT__',count)
 for(let [n,v] of Object.entries(files)){
  if(typeof DOMParser!=='undefined'&&new DOMParser().parseFromString(v,'application/xml').getElementsByTagName('parsererror').length)throw Error('Invalid PowerPoint part '+n)
  zip.file(n,v)
 }
 for(let [n,v] of Object.entries(artwork))zip.file(n,v,{base64:true})
 return zip.generateAsync({type:'blob'})
}
$('#ppt').onclick=()=>{
 const initial=selectedDates()
 modal('Export to PowerPoint',
 '<p>Choose the dates for the tables. Weeks run Sunday to Saturday. W1 starts on the first Sunday of each month. A week crossing into the next month stays with its starting Sunday.</p><form id="exportForm"><div class="row">'+
 field('Start date','from',initial[0],'date','required min="1000-01-01" max="9999-12-31"')+
 field('End date','to',initial[1],'date','required min="1000-01-01" max="9999-12-31"')+
 '</div><button type=button class=link id=resetDates>Reset to selected '+['week','month','year'][mode]+'</button>'+
 '<label>Report format<select id=reportFormat><option value=auto>Auto Detect</option><option value=weekly>Weekly Report</option><option value=monthly>Monthly Report</option><option value=yearly>Yearly Report</option></select></label>'+
 '<div id=formatPreview aria-live=polite hidden></div>'+
 '<label>Slides<select id=scope><option value=all>Cover, summary and separate tables</option><option value=summary>Cover and summary</option>'+
 (view===1?'<option value=filtered>Cover, summary and filtered tables</option>':'')+'</select></label>'+
 '<label id=sampleOption hidden>Reporting dates<select id=grouping><option value=dates>Use work log dates</option><option value=sample>Match December sample grouping and approval chart</option></select></label>'+
 '<div id=monthlyFields hidden><label>Summary notes (optional)<textarea id=monthlyNotes rows="3" maxlength="250" placeholder="Explain changes between months"></textarea></label><label id=otherLabel>Others (optional)<textarea id=monthlyOthers rows="3" maxlength="380" placeholder="Other work this month, one item per line"></textarea></label></div>'+
 '<p id=preview aria-live=polite></p><button class=primary id=generate>Download .pptx</button></form>')
 const form=$('#exportForm'),{from,to}=form.elements,b=$('#generate'),hint=$('#preview')
 function update(){
  b.disabled=true
  const preview=$('#formatPreview')
  preview.hidden=true
  const range=[parseWorkDate(from.value),parseWorkDate(to.value)],detail=$('#scope').value==='filtered',include=$('#scope').value!=='summary'
  if(!range[0]||!range[1]){hint.textContent='Enter both dates as DD-MM-YYYY.';return}
  if(range[1]<range[0]){hint.textContent='The end date must be on or after the start date.';return}
  const choice=resolveReport(range,$('#reportFormat').value)
  if(!choice){$('#monthlyFields').hidden=$('#sampleOption').hidden=true;hint.textContent='Choose Weekly, Monthly or Yearly for this custom range.';return}
  const sample=choice==='weekly'&&!detail&&['2026-11-30','2026-12-07'].includes(range[0])&&range[1]===shift(range[0],6)&&rows.some(r=>r.id==='1-183')
  $('#sampleOption').hidden=!sample
  const match=sample&&$('#grouping').value==='sample'
  const {list,excluded,step,week,buckets,monthly}=gather(match,range,detail,choice)
  const comparison=buckets.filter(([label])=>label!=='Month only')
  const labels=comparison.map(([label])=>label)
  const label=choice[0].toUpperCase()+choice.slice(1)+' Report'
  const span=labels[0]+(labels.length>1?' – '+labels.at(-1):'')
  preview.innerHTML='<strong>'+label+'</strong><span>'+range.map(shortDate).join(' – ')+'</span><span>Chart comparison</span><b>'+html(span)+'</b><span>Template</span><b>'+(monthly?'13':'4')+'. Support &amp; Administration</b>'
  preview.hidden=false
  $('#monthlyFields').hidden=!monthly
  $('#otherLabel').hidden=!include
  const notes=monthly?$('#monthlyNotes').value.trim():'',others=monthly&&include?$('#monthlyOthers').value.trim():''
  const warning=(excluded?' Entries with only a month are included only for full months.':'')+(list.some(r=>r.reportIndex!=null)?' Document Creation uses December reporting dates for month-only imports.':'')
  if(!list.length&&!others&&!(week&&buckets.some(b=>b[1].length))){hint.textContent='No matching entries for these dates.'+warning;return}
  const count=(include?pagesFor(list,monthly,others).length:0)+2
  const items=categoryOrder.filter(i=>subset(list,i).length).map(i=>{const a=subset(list,i);return i===2?num(a.length)+' documents ('+done(a)+' done, '+(a.length-done(a))+' ongoing)':num(sum(list,i))+' '+['min','words','','approvals'][i]})
  hint.textContent=count+(count===1?' slide · ':' slides · ')+(items.join(' · ')||'No detail rows')+'. '+(match?'Uses the December sample cutoff and sample approval totals where no manual counts exist. ':'')+(monthly?'Monthly comparison through '+buckets.at(-1)[0]+'. Tables cover the selected dates.':week?'W'+week+' is highlighted. Later weeks show zero.'+((day(range[1])-day(range[0]))/86400000>69?' Charts show the final reporting month. Tables cover all selected dates.':''):'Charts grouped by '+step+'.')+warning
  b.disabled=false
  return {match,detail,include,range,notes,others,choice}
 }
 form.oninput=update;form.onchange=update
 $('#resetDates').onclick=()=>{[from.value,to.value]=initial.map(d=>fmt(d));validateDate(from);validateDate(to);update()}
 update()
 form.onsubmit=async e=>{
  e.preventDefault()
  const config=update();if(!config)return
  const {match,detail,include,range,notes,others,choice}=config
  b.disabled=true;b.textContent='Preparing slides…'
  try{
   const file=await exportSlides(match,detail,include,range,notes,others,choice)
   download('Support-and-Adm-'+choice+'-'+(detail?'tables-':'')+range.map(shortDate).join('_to_')+'.pptx',file,file.type)
   dialog.close()
  }catch(err){console.error(err);b.textContent='Export failed. Retry';b.disabled=false}
 }
}
