import {createClient} from "npm:@supabase/supabase-js@2"
const url=Deno.env.get("SUPABASE_URL")!
const headers={"Access-Control-Allow-Origin":"https://ireneezheng.github.io","Access-Control-Allow-Headers":"apikey, authorization, content-type, x-client-info","Cache-Control":"no-store"}
const reject=()=>Response.json({error:"Invalid login"},{headers,status:401})
Deno.serve(async req=>{
 if(req.method==="OPTIONS")return new Response("ok",{headers})
 if(req.method!=="POST")return reject()
 try{
  const {username,password}=await req.json()
  if(typeof username!=="string"||!/^[a-z][a-z0-9_.-]{2,23}$/.test(username)||typeof password!=="string"||!password||password.length>1024)return reject()
  const options={auth:{persistSession:false,autoRefreshToken:false}}
  const admin=createClient(url,Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!,options)
  const {data}=await admin.from("worklogs").select("owner").eq("username",username).maybeSingle()
  if(!data)return reject()
  const {data:{user}}=await admin.auth.admin.getUserById(data.owner)
  if(!user?.email)return reject()
  const auth=createClient(url,Deno.env.get("SUPABASE_ANON_KEY")!,options)
  const {data:{session}}=await auth.auth.signInWithPassword({email:user.email,password})
  if(!session||session.user.id!==data.owner)return reject()
  return Response.json({access_token:session.access_token,refresh_token:session.refresh_token},{headers})
 }catch{return reject()}
})
