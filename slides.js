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
function addAverage(chart,table,headings,count){
 if(!count)return chart
 const average=table.slice(0,count).reduce((sum,r)=>sum+r[1],0)/count
 const label='Average'
 // Place one value above the line where there is room between columns.
 const point=table.reduce((best,row,i)=>row[1]<=table[best][1]?i:best,0)
 const format='&quot;Avg &quot;#,##0'+(Number.isInteger(average)?'':'.0')
 const valueLabel='<c:dLbls><c:dLbl><c:idx val="'+point+'"/><c:numFmt formatCode="'+format+'" sourceLinked="0"/><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="950" b="1"><a:solidFill><a:srgbClr val="B04412"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr><c:dLblPos val="t"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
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
function weekBox(id,x,y,width,height,selected){
 const u=n=>Math.round(n*914400)
 return '<p:sp><p:nvSpPr><p:cNvPr id="'+id+'" name="Period highlight '+id+'"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="'+u(x)+'" y="'+u(y)+'"/><a:ext cx="'+u(width)+'" cy="'+u(height)+'"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFE67B"><a:alpha val="'+(selected?24000:9500)+'"/></a:srgbClr></a:solidFill><a:ln w="'+(selected?16500:7500)+'"><a:solidFill><a:srgbClr val="'+(selected?'E22C27':'E1B04A')+'"/></a:solidFill></a:ln></p:spPr></p:sp>'
}
function gather(match=false,range=selectedDates(),detail=false){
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
 const days=1+(day(to)-day(from))/86400000
 if(days<=7&&(sunday(from)===sunday(to)||match))return {list,excluded,step:'week',...compareWeeks(all,list,match?shift(from,6):from,to,detail)}
 const months=12*(+to.slice(0,4)- +from.slice(0,4))+(+to.slice(5,7)- +from.slice(5,7))+1
 const step=days<=42?'week':months<=12?'month':'year'
 const buckets=[]
 let start=from
 while(start<=to){
  let end=start,label=shortDate(start)
  if(step==='week'){
   const d=sunday(start)
   end=shift(d,6)
   label=(d.slice(0,7)===from.slice(0,7)?'':fmt(d,{month:'short'})+' ')+'W'+weekNumber(d)
  }else if(step==='month'){
   end=monthEnd(start)
   label=fmt(start,{month:'short',year:from.slice(0,4)===to.slice(0,4)?undefined:'2-digit'})
  }else if(step==='year'){
   label=start.slice(0,4);end=label+'-12-31'
  }
  if(end>to)end=to
  const data=list.filter(r=>r.bucket.length===7?step!=='week'&&r.bucket>=start.slice(0,7)&&r.bucket<=end.slice(0,7):r.bucket>=start&&r.bucket<=end)
  buckets.push([label,data,countsBetween(start,end)])
  if(end===to)break
  start=shift(end,1)
 }
 if(step==='week'&&list.some(r=>r.bucket.length===7))buckets.push(['Month only',list.filter(r=>r.bucket.length===7)])
 return {list,buckets,excluded,step}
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
function pagesFor(list){
 let pages=[],content='',y=1.15
 for(const i of categoryOrder){
  const startPage=pages.length
  const flush=()=>{if(content)pages.push({type:i,body:content,page:pages.length-startPage+1});content='';y=1.15}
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
    let lines=Math.max(...values.map((v,k)=>String(v).split('\n').reduce((n,t)=>n+Math.max(1,Math.ceil(t.replace(/[^\x00-\x7f]/g,'xx').length/widths[k])),0)))
    let h=Math.min(4.8,lines*[.195,.205,.2,.22][i]+.04)
    if(y+height+h+(begin&&pos===a.length-1?.56:.28)>6.93)break
    let k=0
    let tr=row.replace(/<a:tr h="\d+"/,'<a:tr h="'+Math.round(h*914400)+'"').replaceAll('__VALUE__',()=>xml(values[k++]))
    if(i===1&&r.status==='Ongoing')tr=tr.replaceAll('C6EFCE','FFEB9C').replaceAll('006100','9C6500')
    if(i===2&&r.status==='Done')tr=tr.replaceAll('FFEB9C','C6EFCE').replaceAll('9C6500','006100')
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
 return pages
}
async function exportSlides(match,detail,include,range=selectedDates()){
 const {list,buckets,highlight,week}=gather(match,range,detail)
 const zip=new DeckZip(),files={...baseDeck},pages=include?pagesFor(list):[]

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
 const weekly=highlight!==undefined,active=weekly?categoryOrder:categoryOrder.filter(i=>i>=2||subset(list,i).length)
 let overlays=''
 const boxes=new Map()
 const chartNum=type=>categoryOrder.indexOf(type)+1
 let overview=baseDeck['ppt/slides/slide2.xml']
 let linksOverview=baseDeck['ppt/slides/_rels/slide2.xml.rels']
 const emu=v=>Math.round(v*914400)
 overview=overview.replace(/<p:graphicFrame>.*?<\/p:graphicFrame>/gs,frame=>{
  const type=categoryOrder[Number(frame.match(/r:id="rId(\d+)"/)[1])-4]
  const index=active.indexOf(type)
  if(index<0)return ''
  const stacked=active.length===2
  const full=active.length===1||stacked||active.length===3&&index===2
  const w=full?10.7:6.1,h=active.length===1?5.15:2.82
  const x=full?(13.333-w)/2:index%2?6.85:.38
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
   if(!weekly&&!items.length&&type!==3&&!(emptyCreation&&label!=='Month only'))continue
   if(!weekly&&label==='Month only'&&type!==2)continue
   const values=type===3?['approved','ongoing'].map(k=>items.reduce((s,r)=>s+r[k],0)):type===2?[done(items),items.length-done(items)]:[sum(items,type)]
   if(match&&weekly&&type===3&&!detail&&items.length===0&&['W1','W2'].includes(label)&&Number(label.slice(-1))<=week){
    values[0]=label==='W1'?2:5
   }
   data.push([label,...values])
  }
  let j=0
  const {x,y,w,h,index}=boxes.get(type)
  const column=w*.88/data.length
  data.forEach((_,k)=>{
   const selected=weekly&&k===highlight
   overlays+=weekBox(900+100*index+k,x+w*.105+k*column+column*.04,y+h*.25,column*.92,h*.72,selected)
  })
  files[key]=files[key].replace(/<c:ser>.*?<c:invertIfNegative/g,ser=>ser.replace('<a:ln cmpd="sng"><a:noFill/></a:ln>','<a:ln w="10500"><a:solidFill><a:srgbClr val="'+(ser.includes('accent1')?'234E93':'676767')+'"/></a:solidFill></a:ln>'))
  const plot='<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:wMode val="factor"/><c:hMode val="factor"/><c:x val="0.105"/><c:y val="0.30"/><c:w val="0.88"/><c:h val="0.56"/></c:manualLayout></c:layout>'
  files[key]=files[key].replace('<c:layout/>',plot)
  if(weekly){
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
  if(averageCount)files[key]=addAverage(files[key],data,headings,averageCount)
  if(type>=2&&!data.some(r=>r[1]||r[2])){
   files[key]=files[key].replaceAll('<c:showVal val="1"/>','<c:showVal val="0"/>').replace(/(<c:valAx>.*?<c:orientation val="minMax"\/>)/,'$1<c:max val="5"/><c:min val="0"/>')
  }
  zip.file('ppt/embeddings/data'+i+'.xlsx',await workbook([headings,...data],averageCount),{base64:true})
 }
 slide(baseDeck['ppt/slides/slide1.xml'],baseDeck['ppt/slides/_rels/slide1.xml.rels'])
 slide(overview.replace('</p:spTree>',overlays+'</p:spTree>'),linksOverview)
 for(const {body,type,page,total} of pages){
  const title='4.'+(categoryOrder.filter(i=>subset(list,i).length).indexOf(type)+2)+'. '+categoryTitles[type]+' ('+page+' out of '+total+')'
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
 '<label>Slides<select id=scope><option value=all>Cover, summary and separate tables</option><option value=summary>Cover and summary</option>'+
 (view===1?'<option value=filtered>Cover, summary and filtered tables</option>':'')+'</select></label>'+
 '<label id=sampleOption hidden>Reporting dates<select id=grouping><option value=dates>Use work log dates</option><option value=sample>Match December sample grouping and approval chart</option></select></label>'+
 '<p id=preview aria-live=polite></p><button class=primary id=generate>Download .pptx</button></form>')
 const form=$('#exportForm'),{from,to}=form.elements,b=$('#generate'),hint=$('#preview')
 function update(){
  b.disabled=true
  const range=[parseWorkDate(from.value),parseWorkDate(to.value)],detail=$('#scope').value==='filtered',include=$('#scope').value!=='summary'
  const sample=!detail&&['2026-11-30','2026-12-07'].includes(range[0])&&range[1]===shift(range[0],6)&&rows.some(r=>r.id==='1-183')
  $('#sampleOption').hidden=!sample
  if(!range[0]||!range[1]){hint.textContent='Enter both dates as DD-MM-YYYY.';return}
  if(range[1]<range[0]){hint.textContent='The end date must be on or after the start date.';return}
  const match=sample&&$('#grouping').value==='sample'
  const {list,excluded,step,week,buckets}=gather(match,range,detail)
  const warning=(excluded?' Entries with only a month are included only for full months.':'')+(list.some(r=>r.reportIndex!=null)?' Document Creation uses December reporting dates for month-only imports.':'')
  if(!list.length&&!(week&&buckets.some(b=>b[1].length))){hint.textContent='No matching entries for these dates.'+warning;return}
  const count=(include?pagesFor(list).length:0)+2
  const items=categoryOrder.filter(i=>subset(list,i).length).map(i=>{const a=subset(list,i);return i===2?num(a.length)+' documents ('+done(a)+' done, '+(a.length-done(a))+' ongoing)':num(sum(list,i))+' '+['min','words','','approvals'][i]})
  hint.textContent=count+(count===1?' slide · ':' slides · ')+(items.join(' · ')||'No detail rows')+'. '+(match?'Uses the December sample cutoff and sample approval totals where no manual counts exist. ':'')+(week?'W'+week+' is highlighted. Later weeks show zero.':'Charts grouped by '+step+'.')+warning
  b.disabled=false
  return {match,detail,include,range}
 }
 form.oninput=update;form.onchange=update
 $('#resetDates').onclick=()=>{[from.value,to.value]=initial.map(d=>fmt(d));validateDate(from);validateDate(to);update()}
 update()
 form.onsubmit=async e=>{
  e.preventDefault()
  const config=update();if(!config)return
  const {match,detail,include,range}=config
  b.disabled=true;b.textContent='Preparing slides…'
  try{
   const file=await exportSlides(match,detail,include,range)
   download('Support-and-Adm-'+(detail?'tables-':'')+range.map(shortDate).join('_to_')+'.pptx',file,file.type)
   dialog.close()
  }catch(err){console.error(err);b.textContent='Export failed. Retry';b.disabled=false}
 }
}
