// Write standard ZIP records for the PowerPoint package and embedded workbooks.
class DeckZip{
 constructor(){this.files=new Map()}
 file(name,value,opts){this.files.set(name,opts?.base64?Uint8Array.from(atob(value),c=>c.charCodeAt(0)):new TextEncoder().encode(value))}
 async generateAsync({type}){
  const head=[],dir=[],enc=new TextEncoder()
  let offset=0,size=0
  const long=n=>[n&255,(n>>>8)&255,(n>>>16)&255,n>>>24],short=n=>[n&255,(n>>>8)&255]
  const order=k=>k==='[Content_Types].xml'?0:k==='_rels/.rels'?1:2
  for(const [name,data] of [...this.files].sort(([a],[b])=>order(a)-order(b))){
   let crc=-1,packed=data,method=0
   for(let byte of data){crc^=byte;for(let j=0;j<8;j++)crc=(crc>>>1)^((crc&1)?0xedb88320:0)}
   if(data.length>400&&name.endsWith('.xml')&&typeof CompressionStream!=='undefined'){
    try{
     const stream=new Blob([data]).stream().pipeThrough(new CompressionStream('deflate-raw'))
     packed=new Uint8Array(await new Response(stream).arrayBuffer());method=8
    }catch{packed=data;method=0}
   }
   const path=enc.encode(name),common=[20,0,0,0,method,0,0,0,33,80,...long(~crc),...long(packed.length),...long(data.length),...short(path.length),0,0]
   const local=new Uint8Array([80,75,3,4,...common,...path])
   const central=new Uint8Array([80,75,1,2,20,0,...common,...Array(10).fill(0),...long(offset),...path])
   head.push(local,packed);dir.push(central);offset+=local.length+packed.length;size+=central.length
  }
  const n=short(this.files.size)
  let blob=new Blob([...head,...dir,new Uint8Array([80,75,5,6,0,0,0,0,...n,...n,...long(size),...long(offset),0,0])],{type:'application/vnd.openxmlformats-officedocument.presentationml.presentation'})
  if(type==='base64'){let s='';for(let v of new Uint8Array(await blob.arrayBuffer()))s+=String.fromCharCode(v);return btoa(s)}
  return blob
 }
}
