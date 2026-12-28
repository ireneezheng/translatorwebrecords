let approvals={}
function validApprovals(obj){
 return obj&&typeof obj==='object'&&!Array.isArray(obj)&&Object.entries(obj).every(([d,v])=>/^\d{4}-\d\d-\d\d$/.test(d)&&iso(day(d))===d&&Array.isArray(v)&&v.length===2&&v.every(n=>Number.isSafeInteger(n)&&n>=0))
}
function countsBetween(from,to){
 let out=[null,null]
 for(const [d,a] of Object.entries(approvals))if(d>=from&&d<=to){out[0]+=a[0];out[1]+=a[1]}
 return out
}
function approvalTotals(d){
 return d.length===10?countsBetween(d,d):countsBetween(d+'-01',d+'-31')
}
function bounds(){
 return mode===0?[groups[0].d,groups[6].d]:mode===1?[anchor.slice(0,7)+'-01',anchor.slice(0,7)+'-31']:[anchor.slice(0,4)+'-01-01',anchor.slice(0,4)+'-12-31']
}
// Keep daily counts in the original backup format. Each date is one log entry.
function approvalRows(){
 return Object.entries(approvals).map(([date,[approved,ongoing]])=>({
  date,type:3,name:'Daily approval counts',approved,ongoing,amount:approved+ongoing,
  info:num(approved)+' approved · '+num(ongoing)+' ongoing',
  status:ongoing?(approved?'Mixed':'Ongoing'):(approved?'Approved':'Recorded')
 }))
}
function approvalFields(form,date,existing){
 const el=form.elements
 $('#fields').innerHTML=field('Work date','date',date,'date',existing?'readonly':'required')+
 '<div class=row>'+['Approved','Ongoing'].map(s=>field(s,s.toLowerCase(),'','number','min=0 max=999999999 required')).join('')+'</div><p id=hint></p>'
 function fill(){
  const a=approvals[parseWorkDate(el.date.value)]
  el.approved.value=a?.[0]??''
  el.ongoing.value=a?.[1]??''
  $('#hint').textContent=a?'Saving replaces the approval counts for this date.':'Enter daily counts. Each report adds the counts for its dates.'
 }
 el.date.onchange=fill;fill()
}
async function storeCounts(date,values){
 const next={...approvals}
 if(values)next[date]=values
 else delete next[date]
 if(validApprovals(next)&&await save(rows,next)){
  dialog.close();anchor=date;filter=query=statusFilter='';render()
 }
}
