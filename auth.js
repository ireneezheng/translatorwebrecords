const loginForm=$('#login'), notice=$('#message'), googleBtn=$('#google')
let client, uid, revision, writing=false
function busy(value){
 for(const field of [...loginForm.elements,googleBtn]) field.disabled=value
}
async function leave(){
 document.body.classList.add('locked')
 dialog.close()
 $('#body').replaceChildren()
 $('#modal').replaceChildren()
 rows=[]; approvals={}; uid=null
 try{await client.auth.signOut({scope:'local'})}finally{location.replace(location.pathname)}
}
$('#logout').onclick=$('#retry').onclick=leave
async function enter(){
 const {data,error}=await client.auth.getUser()
 if(error||!data.user)throw Error('Please sign in again.')
 const result=await client.from('worklogs').select('owner,username,payload,revision').eq('owner',data.user.id).maybeSingle()
 if(result.error||!result.data){
  $('#retry').hidden=false
  throw Error(result.error?'Could not load reports. Check your connection.':'This account has no TranslatorWeb invitation.')
 }
 const record=result.data
 uid=record.owner
 revision=record.revision
 rows=record.payload.rows
 approvals=record.payload.approvals
 $('#owner').textContent=record.username
 loginForm.reset()
 render()
 document.body.classList.remove('locked')
}
async function save(a,counts=approvals){
 if(!uid||writing)return false
 writing=true
 const owner=uid
 try{
  const {data,error}=await client.from('worklogs').update({payload:{rows:a,approvals:counts},revision:revision+1})
   .eq('owner',owner).eq('revision',revision).select('revision').maybeSingle()
  if(error)throw error
  if(!data){alert('Save stopped. The report changed or access expired. Copy your edits and reload.');return false}
  if(uid!==owner)return false
  revision=data.revision;rows=a;approvals=counts
  return true
 }catch{alert('Could not confirm save. Check your connection and reload before retrying.');return false}
 finally{writing=false}
}
async function attempt(fn){
 busy(true);notice.textContent='Signing in…'
 try{await fn()}catch(e){notice.textContent=e.message||'Unable to sign in.'}
 finally{busy(false)}
}
async function startAccount(){
 busy(true)
 const {url,publishableKey}=window.WORKLOG_CONFIG
 if(!url||!publishableKey){
  window.WORKLOG_SUPABASE_READY?.catch(()=>{})
  notice.textContent='Account setup is pending. Sign-in is unavailable.'
  return
 }
 await window.WORKLOG_SUPABASE_READY
 client=window.supabase.createClient(url,publishableKey,{auth:{storageKey:'translatorweb-auth-v1',flowType:'pkce'}})
 client.auth.onAuthStateChange((event,session)=>{
  if(uid&&session?.user.id!==uid){document.body.classList.add('locked');location.reload()}
 })
 window.addEventListener('pageshow',e=>{if(e.persisted)location.reload()})
 loginForm.onsubmit=e=>{
  e.preventDefault()
  attempt(async()=>{
   const id=loginForm.elements.loginId.value.trim().toLowerCase(),password=loginForm.elements.pass.value
   loginForm.elements.pass.value=''
   if(id.includes('@')){
    const {error}=await client.auth.signInWithPassword({email:id,password})
    if(error)throw Error('Check your email and password.')
   }else{
    const {data,error}=await client.functions.invoke('translator-login',{body:{username:id,password}})
    if(error||!data?.access_token||!data.refresh_token)throw Error('Check your username and password or try again later.')
    const result=await client.auth.setSession(data)
    if(result.error)throw Error('Please sign in again.')
   }
   await enter()
  })
 }
 googleBtn.onclick=()=>attempt(async()=>{
  const {error}=await client.auth.signInWithOAuth({provider:'google',options:{redirectTo:new URL('./',location.href).href}})
  if(error)throw Error('Google sign-in is unavailable.')
 })
 const {data,error}=await client.auth.getSession()
 if(error)throw error
 busy(false)
 notice.textContent='Invited TranslatorWeb accounts only.'
 if(data.session)await attempt(enter)
}
startAccount().catch(()=>{notice.textContent='Unable to connect. Reload and try again.'})
