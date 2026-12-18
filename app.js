const $=s=>document.querySelector(s), html=s=>String(s??'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;'), num=n=>n.toLocaleString('en-US')
const names=['Live translation','Document translation','Document creation','Document approvals'],units=['minutes','words','documents','documents'],colors=['#3668f6','#8960ed','#10b399','#ea851b'],views=['Overview','Work log','Reports'],modes=['Weekly','Monthly','Yearly']
const paths=['M3 3h7v7H3z M14 3h7v7h-7z M3 14h7v7H3z M14 14h7v7h-7z','M9 6h12M9 12h12M9 18h12M3 6h1M3 12h1M3 18h1','M4 20V10m7 10V4m7 16v-7','M4 6a8 3 0 1 0 16 0a8 3 0 1 0-16 0v12a8 3 0 0 0 16 0V6M4 12a8 3 0 0 0 16 0','M12 4v16M4 12h16','M14 6l-6 6 6 6','M10 6l6 6-6 6','M4 5h16v16H4zM8 3v4m8-4v4M4 10h16','M4 20l1-5L17 3l4 4L9 19zM14 6l4 4','M6 6l12 12M18 6L6 18']
const icon=i=>'<svg aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linejoin="round" stroke-linecap="round"><path d="'+paths[i]+'"/></svg>'
function art(i){
 if(i===3)return '<svg class="art" viewBox="0 0 120 120" aria-hidden="true"><circle cx="60" cy="60" r="51" fill="#fff3e2"/><g transform="rotate(10 60 60)"><rect x="28" y="20" width="64" height="83" rx="10" fill="#f39739"/><rect x="35" y="28" width="50" height="68" rx="5" fill="#fff9ef"/><rect x="44" y="15" width="32" height="18" rx="6" fill="#d96b17"/><path d="M46 60l10 10 19-21" fill="none" stroke="#ea851b" stroke-width="7" stroke-linecap="round" stroke-linejoin="round"/></g></svg>' 
 const a=['<g transform="rotate(25 60 60)"><path d="M60 76v23M44 100h32M34 49v7a26 26 0 0 0 52 0v-7" fill="none" stroke="#254ad1" stroke-width="6" stroke-linecap="round"/><rect x="43" y="15" width="34" height="57" rx="17" fill="url(#g0)"/><path d="M45 36h10m-10 8h10m-10 8h10m11-16h9m-9 8h9m-9 8h9" stroke="#c6deff" stroke-width="3" stroke-linecap="round"/></g><path d="M87 21q8 5 8 13m-4-21q12 6 13 20M25 34l-5-5m6 16-9 1" stroke="#689aff" stroke-width="3.5" fill="none" stroke-linecap="round"/>',
 '<g transform="rotate(-12 44 51)"><rect x="15" y="18" width="57" height="69" rx="9" fill="url(#g1)"/><text x="42" y="64" fill="white" text-anchor="middle" font-family="Arial" font-weight="bold" font-size="40">A</text></g><g transform="rotate(11 75 70)"><rect x="47" y="40" width="57" height="62" rx="9" fill="#e5dcff" stroke="#fff" stroke-width="3"/><path d="M76 52v5M58 59h35M65 59q3 19 27 29M86 59q-3 19-26 29" stroke="#7747df" stroke-width="4" stroke-linecap="round" fill="none"/></g>',
 '<g transform="rotate(-10 60 60)"><rect x="21" y="18" width="64" height="82" rx="9" fill="url(#g2)"/><path d="M34 37h37M34 49h31M34 61h20M34 82h14" stroke="white" stroke-width="4" stroke-linecap="round"/></g><g transform="rotate(37 80 60)"><rect x="72" y="16" width="17" height="67" rx="4" fill="#087f78"/><path d="M72 31h17v52H72z" fill="#73e5cf"/><path d="M80 31h9v52h-9z" fill="#19bca6"/><path d="M72 83h17l-8.5 16z" fill="#126d71"/></g>']
 return '<svg class="art" viewBox="0 0 120 120" aria-hidden="true"><defs><linearGradient id="g'+i+'" x2=".65" y2="1"><stop stop-color="'+['#8cbaff','#c5a7ff','#70e8d5'][i]+'"/><stop offset="1" stop-color="'+['#2858ef','#7543df','#02a48c'][i]+'"/></linearGradient></defs><g fill="'+colors[i]+'"><circle cx="60" cy="62" r="52" opacity=".075"/><circle cx="15" cy="81" r="4" opacity=".35"/><circle cx="101" cy="92" r="3" opacity=".55"/><circle cx="39" cy="12" r="3" opacity=".55"/></g>'+a[i]+'</svg>'
}
const iso=d=>d.toISOString().slice(0,10),today=()=>new Date().toLocaleDateString('sv-SE',{timeZone:'Asia/Jakarta'}),day=s=>new Date(s+'T00:00:00Z'),shift=(d,n)=>iso(new Date(+day(d)+86400000*n)),fmt=(s,o)=>!s?'':!o?s.split('-').reverse().join('-'):new Date((s.length===7?s+'-01':s)+'T00:00:00Z').toLocaleDateString('en-GB',{timeZone:'UTC',...(s.length===7?{month:'short',year:'numeric'}:o)})
let rows=[],view=0,mode=2,anchor=today(),metric=0,filter='',query='',statusFilter='',key='worklog-v1:'+location.pathname.replace(/index\.html$/,''),periodRows=[],groups=[]
const sum=(a,i)=>a.reduce((n,r)=>n+(r.type===i?r.amount||0:0),0),totals=a=>names.slice(0,3).map((_,i)=>sum(a,i)),subset=(a,i)=>a.filter(r=>r.type===i),done=a=>a.filter(r=>r.status==='Done').length
const sunday=d=>shift(d,-day(d).getUTCDay())
const weekNumber=d=>Math.ceil(Number(sunday(d).slice(-2))/7)
// The December reporting template supplies cutoffs for three month-only imports.
// Retain original dates in storage. An explicit work-log date always takes priority.
function reportingRows(){
 return rows.map((r,index)=>{
  if(r.type!==2||r.date!=='2026-11'||!['3-89','3-90','3-91'].includes(r.id))return r
  return {...r,date:r.id==='3-89'?'2026-12-06':'2026-12-07',reportIndex:index}
 }).concat(approvalRows())
}
function period(){
 let y=+anchor.slice(0,4),m=+anchor.slice(5,7),first=[sunday(anchor),anchor.slice(0,7)+'-01',y+'-01-01'][mode],last=[shift(first,6),iso(new Date(Date.UTC(y,m,0))),y+'-12-31'][mode]
 let label=['W'+weekNumber(first)+' · '+fmt(first)+' – '+fmt(last),fmt(anchor.slice(0,7)),y][mode]
 periodRows=reportingRows().filter(r=>r.date.length===7?mode>0&&r.date>=first.slice(0,7)&&r.date<=last.slice(0,7):r.date>=first&&r.date<=last).reverse().sort((a,b)=>b.date.localeCompare(a.date))
 groups=Array.from({length:[7,+last.slice(-2),12][mode]},(_,i)=>{
 let d=mode===2?y+'-'+String(i+1).padStart(2,'0'):shift(first,i)
 return {label:mode===2?fmt(d+'-01',{month:'short'}):mode===1?i+1:fmt(d,{weekday:'short'}),data:periodRows.filter(r=>r.date.startsWith(d)),d}})
 if(mode===1&&periodRows.some(r=>r.date.length===7))groups.push({label:'Undated',d:first.slice(0,7),data:periodRows.filter(r=>r.date.length===7)})
 return label
}
function move(n){anchor=mode===0?shift(anchor,n*7):iso(new Date(Date.UTC(+anchor.slice(0,4)+(mode===2?n:0),+anchor.slice(5,7)-1+(mode===1?n:0),1)));render()}
function options(a,v){return a.map((s,i)=>'<option value="'+i+'" '+(+v===i&&v!==''?'selected':'')+'>'+s+'</option>').join('')}
function render(){
 $('nav').innerHTML=views.map((v,i)=>'<button class="'+(view===i?'active':'')+'" onclick="navigate('+i+')">'+icon(i)+v+'</button>').join('')
 $('h1').textContent=view?views[view]:'Work overview'
 $('#when').innerHTML=icon(7)+period()
 $('.switch').innerHTML=modes.map((v,i)=>'<button class="'+(mode===i?'active':'')+'" onclick="mode='+i+';render()">'+v+'</button>').join('')
 let [approved,ongoing]=countsBetween(...bounds()),a=periodRows,c=subset(a,2),counts=names.map((_,i)=>subset(a,i).length),details=[counts[0]+(counts[0]===1?' session':' sessions'),counts[1]+(counts[1]===1?' document':' documents'),done(c)+' done · '+(c.length-done(c))+' ongoing',approved==null?'No counts entered':num(approved)+' approved · '+num(ongoing)+' ongoing']
 let cards='<div class="cards">'+names.map((s,i)=>'<article class="card"><h2>'+s+'</h2><div class="number">'+num(sum(a,i))+' <span>'+(sum(a,i)===1?units[i].slice(0,-1):units[i])+'</span></div><small>'+details[i]+'</small>'+art(i)+'</article>').join('')+'</div>'
 let stops=0,gradient=counts.map((count,i)=>colors[i]+' '+100*stops/a.length+'% '+100*(stops+=count)/a.length+'%').join(',')
 let charts='<div class="charts"><article><div class="row between"><h2>Work activity</h2><select aria-label="Chart category" onchange="metric=+this.value;plot()">'+options(names,metric)+'</select></div><div class=plot></div></article><article><h2>Entries by category</h2><div class=ring style="background:'+(a.length?'conic-gradient('+gradient+')':'#edf1f7')+'"><div class=hole><b>'+a.length+'</b><small>Total entries</small></div></div>'+names.map((s,i)=>'<div class="row legend"><i class=dot style="--c:'+colors[i]+'"></i>'+s+'<b>'+counts[i]+'</b></div>').join('')+'</article></div>'
 $('#body').innerHTML=view===2?cards+reports(): (view?'':cards+charts)+'<article><div class="row between"><h2>'+(view?'Entries':'Recent entries')+'</h2>'+(view?'<button onclick="csv()">Export CSV</button>':'<button class=link onclick="navigate(1)">View all</button>')+'</div>'+(view?'<div class="row filters"><input placeholder="Search entries" aria-label="Search entries" value="'+html(query)+'" oninput="query=this.value;table()"><select aria-label="Category" onchange="filter=this.value;table()"><option value="">All categories</option>'+options(names,filter)+'</select><select aria-label="Status" onchange="statusFilter=this.value;table()"><option value="">All statuses</option>'+['Done','Approved','Ongoing'].map(s=>'<option '+(s===statusFilter?'selected':'')+'>'+s+'</option>').join('')+'</select></div>':'')+'<div id=list></div></article>'
 if(!view)plot()
 if(view!==2)table()
}
function navigate(i){view=i;query=filter=statusFilter='';render();window.scrollTo(0,0)}
function plot(){
 let box=$('.plot');if(!box)return
 let data=groups.filter(g=>g.d.length===10||mode===2),values=data.map(g=>sum(g.data,metric)),w=box.clientWidth,h=box.clientHeight-29,x0=metric===1?51:39,top=18,color=colors[metric]
 let rough=Math.max(1,...values)/4,base=10**Math.floor(Math.log10(rough)),step=Math.max(1,[1,1.5,2,2.5,3,4,5,6,8,10].find(n=>n*base>=rough)*base)
 let sx=(w-x0-15)/(data.length-1),x=i=>x0+i*sx,y=v=>h-(h-top)*v/(step*4),path='M'+x0+' '+y(values[0]),svg='<svg><defs><linearGradient id=shade x2="0" y2="1"><stop stop-color="'+color+'" stop-opacity=".24"/><stop offset="1" stop-color="'+color+'" stop-opacity=".02"/></linearGradient></defs>'
 const txt=(a,b,t,align='middle')=>'<text x="'+a+'" y="'+b+'" fill="#677690" font-size="12" text-anchor="'+align+'">'+t+'</text>'
 for(let i=0;i<5;i++){let n=step*i,b=y(n);svg+=txt(x0-9,b+4,n>=10000?n/1000+'k':num(n),'end')+'<path d="M'+x0+' '+b+'H'+(w-15)+'" stroke="#e2e8f2" stroke-dasharray="4 4"/>'}
 values.forEach((v,i)=>{if(i){let mid=x(i)-sx/2;path+=' C'+mid+' '+y(values[i-1])+' '+mid+' '+y(v)+' '+x(i)+' '+y(v)}
 if(i%Math.ceil((mode===1?24:34)/sx)===0)svg+=txt(x(i),h+23,data[i].label)})
 svg+='<path fill="url(#shade)" d="'+path+'V'+h+'H'+x0+'Z"/><path d="'+path+'" fill="none" stroke="'+color+'" stroke-width="3"/>'
 if(metric<2){
  const recorded=data.filter(g=>g.data.some(r=>r.type===metric))
  if(recorded.length){
   const average=recorded.reduce((s,g)=>s+sum(g.data,metric),0)/recorded.length
   const value=average.toLocaleString('en-US',{maximumFractionDigits:1})
   svg+='<path d="M'+x0+' '+y(average)+'H'+(w-15)+'" stroke="#D35418" stroke-width="2" stroke-dasharray="7 5"/>'
   svg+='<text x="'+(w-15)+'" y="'+(y(average)-6)+'" stroke="white" stroke-width="4" paint-order="stroke" text-anchor="end" font-size="13" font-weight="600" fill="#B04412">Average '+value+' '+units[metric]+'</text>'
  }
 }
 values.forEach((v,i)=>{svg+='<circle cx="'+x(i)+'" cy="'+y(v)+'" r="'+(mode===1?2.6:4)+'" fill="white" stroke="'+color+'" stroke-width="2.5"/><rect data-i="'+i+'" x="'+(x(i)-sx/2)+'" width="'+sx+'" height="'+h+'" fill="transparent"/>'})
 box.innerHTML=svg+'</svg><div class=tip hidden></div>'
 let t=$('.tip');box.onpointermove=e=>{let i=e.target.dataset.i;t.hidden=i==null;if(i!=null){t.textContent=fmt(data[i].d)+' · '+num(values[i])+' '+units[metric];t.style.left=Math.min(w-94,Math.max(94,x(i)))+'px';t.style.top=y(values[i])+'px'}};box.onpointerleave=()=>t.hidden=true
 if(groups.length>data.length&&metric===2)box.insertAdjacentHTML('afterend','<small>Month-only entries appear in the total and report.</small>')
}
window.addEventListener('resize',plot)
function visible(source=periodRows){return source.filter(r=>(filter===''||r.type===+filter)&&(!statusFilter||r.status===statusFilter||r.type===3&&((statusFilter==='Approved'&&r.approved>0)||(statusFilter==='Ongoing'&&r.ongoing>0)))&&[r.name,r.info,r.notes,r.date,fmt(r.date)].join(' ').toLowerCase().includes(query.toLowerCase()))}
function table(){
 let a=view?visible():periodRows.slice(0,5)
 $('#list').innerHTML=(view?'<p>'+a.length+' entries</p>':'')+(a.length?'<div class=table><table><thead><tr><th>Description</th><th>Category</th><th>Date</th><th>Output</th><th>Status</th><th></th></tr></thead><tbody>'+a.map(r=>'<tr><td>'+html(r.name)+'<small>'+html(r.info==='-'?'':r.info)+'</small></td><td><span class=pill style="--c:'+['#2757cb','#7041c7','#007c69','#a6580c'][r.type]+'">'+names[r.type]+'</span></td><td>'+fmt(r.date)+(r.reportIndex!=null?'<small>Reporting date</small>':'')+'</td><td>'+(r.amount==null?'Unknown':r.type===2?'1 document':num(r.amount)+' '+units[r.type])+'</td><td class="'+r.status.toLowerCase()+'">'+r.status+'</td><td><button class=icon aria-label="Edit entry" onclick="edit('+(r.type===3?'&quot;'+r.date+'&quot;':(r.reportIndex??rows.indexOf(r)))+')">'+icon(8)+'</button></td></tr>').join('')+'</tbody></table></div>':'<p>No entries found. Try another period or add an entry.</p>')
}
function summary(a){let c=subset(a,2);return [...totals(a),done(c),c.length-done(c)]}
function reportRows(){
 const v=a=>a.map(n=>n??'–')
 return [['Period','Live minutes','Words','Documents overall','Done','Ongoing','Approved','Pending approval','Approvals overall'],...groups.map(g=>[fmt(g.d),...summary(g.data),...v(mode===1&&g.d.length===7?[null,null]:approvalTotals(g.d)),sum(g.data,3)]),['Total',...summary(periodRows),...v(countsBetween(...bounds())),sum(periodRows,3)]]
}
function reports(){
 let averages=mode===2?'<p>Monthly averages across months with recorded work · '+[0,1].map(i=>{let g=groups.filter(x=>subset(x.data,i).length);return (g.length?num(Math.round(sum(periodRows,i)/g.length)):'—')+' '+units[i]}).join(' · ')+'</p>':'';let missing=periodRows.filter(r=>r.amount==null).length,partial=periodRows.filter(r=>r.date.length===7).length
 return '<article><div class="row between"><h2>'+['Daily','Daily','Monthly'][mode]+' breakdown</h2><button onclick="csv()">Export CSV</button></div><p>Document totals include ongoing work. Approval counts are entered manually. A dash means no count was entered. Weeks run Sunday to Saturday. W1 starts on the first Sunday of the month. Words count on the end date, or the start date if no end date is recorded. Both statuses count toward recorded words.</p>'+averages+'<p>'+(missing?missing+' translations without word counts contribute no words. ':'')+(partial?partial+' entries have only a month. They are excluded from weekly reports.':mode===0?'Month-only entries are excluded.':'')+'</p><div class=table><table>'+reportRows().map((r,i)=>'<tr>'+r.map(v=>i===0||i===groups.length+1?'<th>'+num(v)+'</th>':'<td>'+num(v)+'</td>').join('')+'</tr>').join('')+'</table></div></article>'
}
function download(name,text,type){let a=document.createElement('a');a.href=URL.createObjectURL(text instanceof Blob?text:new Blob([text],{type}));a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),60000)}
function csv(){
 let a=view===2?reportRows():[['Date','Category','Description','Minutes','Words','Status','Requestor / Remarks / Progress','Start','Target','End','Notes','Approved','Ongoing approvals'],...visible().map(r=>[fmt(r.date),names[r.type],r.name,r.type===0?r.amount:'',r.type===1?r.amount:'',r.status,r.info,fmt(r.start),fmt(r.target),fmt(r.end),r.notes,r.approved??'',r.ongoing??''])]
 download('Worklog-'+views[view]+'-'+modes[mode]+'-'+fmt(anchor)+'.csv','\ufeff'+a.map(r=>r.map(v=>'"'+(/^[\s]*[=+@-]/.test(v)?"'":'')+String(v??'').replaceAll('"','""')+'"').join(',')).join('\r\n'),'text/csv')
}
const dialog=$('dialog')
function modal(title,body){$('#modal').innerHTML='<div class="row between"><h2>'+title+'</h2><button class=icon aria-label="Close" onclick="dialog.close()">'+icon(9)+'</button></div>'+body;dialog.showModal()}
function save(a,counts=approvals){try{localStorage.setItem(key,JSON.stringify({rows:a,approvals:counts}));rows=a;approvals=counts;return true}catch{alert('Unable to save. Enable browser storage or free up space.');return false}}
function parseWorkDate(value){
 if(!/^\d{2}-\d{2}-[1-9]\d{3}$/.test(value))return ''
 const s=value.split('-').reverse().join('-')
 return Number.isFinite(+day(s))&&iso(day(s))===s?s:''
}
function validateDate(input){
 const d=parseWorkDate(input.value)
 input.setCustomValidity(input.value&&!d?'Enter a valid date in DD-MM-YYYY format.':'')
 const calendar=input.parentElement.querySelector('input[type=date]')
 if(calendar)calendar.value=d
}
function pickDate(calendar){
 const input=calendar.closest('.dateBox').querySelector('input[type=text]')
 input.value=fmt(calendar.value)
 input.dispatchEvent(new Event('input',{bubbles:true}))
 input.dispatchEvent(new Event('change',{bubbles:true}))
}
function field(label,k,v='',type='text',attr=''){
 if(type!=='date')return '<label>'+label+'<input name="'+k+'" type="'+type+'" value="'+html(v)+'" '+attr+'></label>'
 const picker=attr.includes('readonly')?'':'<span class=calendar>'+icon(7)+'<input type=date aria-label="Calendar for '+label+'" min="1000-01-01" max="9999-12-31" value="'+html(v)+'" onchange="pickDate(this)"></span>'
 return '<div class=dateField><label for="date-'+k+'">'+label+'</label><div class=dateBox><input id="date-'+k+'" type=text name="'+k+'" value="'+html(fmt(v))+'" placeholder="DD-MM-YYYY" maxlength=10 autocomplete=off oninput="validateDate(this)" '+attr+'>'+picker+'</div></div>'
}
function edit(index=-1){
 let isApproval=typeof index==='string',adding=index===-1
 let r=isApproval?{date:index,type:3}:rows[index]||{type:filter===''?0:+filter,date:today(),start:today(),end:today(),status:'Done'}
 modal(adding?'Add entry':'Edit entry','<form><label>Category<select name=type>'+options(adding?names:names.slice(0,isApproval?4:3),r.type)+'</select></label>'+field('Description','name',r.name,'text','required pattern=".*\\S.*" placeholder="Meeting, event or document name"')+'<div id=fields></div><div class="row between">'+(adding?'<button type=button onclick="dialog.close()">Cancel</button>':'<button type=button class=danger id=remove>Delete</button>')+'<button class=primary>Save entry</button></div></form>')
 let f=$('form'),el=f.elements
 if(isApproval)el.type.disabled=true
 function fields(){
 let i=+el.type.value,v=i===r.type?r:{date:today(),start:today(),end:today(),status:'Done'}
 const desc=f.querySelector('input[name=name]')
 desc.disabled=desc.parentElement.hidden=i===3
 if(i===3){approvalFields(f,isApproval?r.date:today(),isApproval);return}
 $('#fields').innerHTML=(i===1?field('Start date','start',v.start,'date','required')+'<div class=row>'+field('Target date','target',v.target,'date')+field('End date','end',v.end,'date')+'</div><small id=aging></small>':field('Work date','date',v.date.length===7?'':v.date,'date',v.date.length===7?'':'required')+(v.date.length===7?'<small>Leave blank to keep '+fmt(v.date)+' without a day.</small>':''))+(i<2?field(i?'Word count':'Duration (minutes)','amount',v.amount,'number',i?'min=0 placeholder="Leave blank if unknown"':'min=1 required'):'')+(i?'<label>Status<select name=status><option>Done</option><option '+(v.status==='Ongoing'?'selected':'')+'>Ongoing</option></select></label>':'')+field(['Requestor','Language direction / remarks','Progress'][i],'info',v.info,'text',i===1?'list=languages':'')+'<datalist id=languages>'+['English','Chinese Mandarin','Bahasa Indonesia'].flatMap(a=>['English','Chinese Mandarin','Bahasa Indonesia'].filter(b=>a!==b).map(b=>'<option>'+a+' to '+b+'</option>')).join('')+'</datalist>'+(i===1?field('Notes','notes',v.notes):'')
 if(i===1){
 let age=()=>{let d=(day(parseWorkDate(el.end.value))-day(parseWorkDate(el.target.value)))/86400000;$('#aging').textContent=Number.isFinite(d)?d===0?'On target':Math.abs(d)+' day(s) '+(d>0?'late':'early'):'Without an end date, words count on the start date.'}
 el.status.onchange=()=>{el.end.value=el.status.value==='Done'?fmt(today()):'';validateDate(el.end);age()};el.end.oninput=el.target.oninput=age;age()
 }}
 el.type.onchange=fields;fields()
 if(!adding)$('#remove').onclick=()=>{let b=$('#remove');b.textContent='Confirm deletion';b.onclick=()=>{if(isApproval)return storeCounts(r.date,null);if(save(rows.filter(x=>x!==r))){dialog.close();render()}}}
 f.onsubmit=e=>{e.preventDefault();if(+el.type.value===3)return storeCounts(parseWorkDate(el.date.value),[+el.approved.value,+el.ongoing.value]);let o=Object.fromEntries(new FormData(f));for(const k of ['date','start','target','end'])if(k in o)o[k]=parseWorkDate(o[k]);o.type=+o.type;o.status=o.status||'Done';o.amount=o.type===2?1:o.amount===''?null:+o.amount;o.date=o.end||o.start||o.date||r.date;o.id=r.id||crypto.randomUUID()
 if(o.end&&o.start>o.end&&!confirm('End date is before start date. Save anyway?'))return
 if(!o.name.trim())return;let a=rows.slice();a[index<0?a.length:index]=o;if(save(a)){dialog.close();anchor=o.date.length===7?o.date+'-01':o.date;filter=query=statusFilter='';render()}}
}
$('#prev').innerHTML=icon(5);$('#next').innerHTML=icon(6);$('#add').innerHTML=icon(4)+'Add entry';$('#dataBtn').innerHTML=icon(3)+'Data'
$('#add').onclick=()=>edit();$('#prev').onclick=()=>move(-1);$('#next').onclick=()=>move(1)
$('#when').onclick=()=>{modal('Go to date','<form>'+field('Choose a day in the reporting period','day',anchor,'date','required')+'<div class="row between"><button type=button id=today>Today</button><button class=primary>Apply</button></div></form>');$('#today').onclick=()=>{anchor=today();dialog.close();render()};$('form').onsubmit=e=>{e.preventDefault();anchor=parseWorkDate(e.target.elements.day.value);dialog.close();render()}}
$('#dataBtn').onclick=()=>modal('Your data','<p>'+rows.length+' entries in this browser. Save a backup before clearing browser data, switching devices or moving to GitHub Pages. Keep the backup private.</p><div class=grid><button class=primary onclick="download(\'Worklog-'+fmt(today())+'.json\',JSON.stringify({rows,approvals}),\'application/json\')">Download backup</button><button onclick="document.querySelector(\'#file\').click()">Restore from backup</button></div>')
$('#file').onchange=async e=>{try{let raw=JSON.parse(await e.target.files[0].text()),a=Array.isArray(raw)?raw:raw.rows,counts=Array.isArray(raw)?approvals:raw.approvals;if(!validApprovals(counts)||!Array.isArray(a)||!a.every(r=>[0,1,2].includes(r.type)&&typeof r.name==='string'&&['Ongoing','Done'].includes(r.status)&&/^\d{4}-\d\d(-\d\d)?$/.test(r.date)&&iso(day(r.date.length===7?r.date+'-01':r.date)).startsWith(r.date)&&(r.amount===null||Number.isSafeInteger(r.amount)&&r.amount>=0)&&[r.info,r.start,r.target,r.end,r.notes].every(x=>x==null||typeof x==='string')))throw Error()
 if(confirm('Replace all '+rows.length+' entries with '+a.length+' entries and the saved approval counts?')&&save(a,counts)){dialog.close();render()}}catch{alert('Please select a valid Worklog JSON backup.')}e.target.value=''}
async function init(){
 let saved=localStorage.getItem(key)
 rows=saved?JSON.parse(saved):[]
 if(!Array.isArray(rows)){approvals=rows.approvals||{};rows=rows.rows}
 render()
}
init().catch(()=>$('#body').textContent='Unable to load work history. Check browser storage and reload the page.')
