// Shallow end-of-page time series or leading spread. Equally spaced observations only.
import fs from 'node:fs'
import {pathToFileURL} from 'node:url'
const esc=x=>String(x).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
const check=(ok,msg)=>{if(!ok)throw new Error(msg)}
const length=(s,size)=>[...String(s)].reduce((n,c)=>n+(c.charCodeAt(0)>127?1:c===' '?0.29:0.57),0)*size
export function render(d){
 const {periods:t,series:ss,ticks}=d
 const wide=d.layout==='exhibit'
 check(wide||d.layout==='foot','Select foot or exhibit')
 check([d.title,d.number,d.source].every(x=>typeof x==='string'&&x.trim()),'Supply number, title and attribution')
 check(t?.length>=3&&t.length<=8&&[1,2].includes(ss?.length),'Use 3–8 equally spaced periods with one or two series')
 check(ticks?.length>=2&&ticks.length<=6&&ticks.every((v,i)=>Number.isFinite(v)&&(!i||v>ticks[i-1])),'Check the axis ticks')
 check(Array.isArray(t)&&t.every(x=>typeof x==='string'?x.trim()&&!/[\r\n\t]/.test(x):Number.isFinite(x)),'Check period names')
 const keys=t.map(x=>String(x).normalize('NFKC').trim().replace(/\s+/g,' ').toLowerCase())
 const years=keys.map(x=>/^(?:fy\s*)?((?:18|19|20|21)\d{2})(?:\s*年(?:度)?)?$/.exec(x)?.[1])
 check(new Set(keys.map((key,i)=>years[i]??key)).size===t.length,'Use distinct periods')
 if(years.every(Boolean))check(years.every((y,i)=>!i||Number(y)===Number(years[i-1])+1),'Use consecutive increasing years')
 check(Array.isArray(ss)&&ss.every(a=>typeof a?.name==='string'&&a.name.trim())&&new Set(ss.map(a=>a.name.trim())).size===ss.length,'Use distinct series names')
 check(d.show==null||(Array.isArray(d.show)&&d.show.every(i=>Number.isInteger(i)&&i>=0&&i<t.length)),'Label index out of range')
 check(d.decimals==null||(Number.isInteger(d.decimals)&&d.decimals>=0&&d.decimals<=5),'Check decimals')
 const lo=ticks[0],hi=ticks.at(-1)
 for(const a of ss){
   check(Array.isArray(a.values)&&a.values.length===t.length&&a.values.every(v=>Number.isFinite(v)&&lo<=v&&v<=hi),'Check the series, range and categories')
   check(a.values.every(v=>Number(v.toFixed(d.decimals??1))===v),'Choose decimals that preserve the original values')
 }
 const W=wide?1152:990,H=wide?696:460
 const bg=wide||d.paper?'#FFFFFF':'#F1F1F1',ink='#111111',note='#484848',accent=d.keyAccent&&!d.mono?'#537A00':ink,green=d.mono?'#777777':'#94CE0C'
 const o=['<svg width="'+W+'" height="'+H+'" viewBox="0 0 '+W+' '+H+'" xmlns="http://www.w3.org/2000/svg" font-family="Arial,Hiragino Sans GB,Microsoft YaHei,Noto Sans CJK SC,sans-serif">','<title>'+esc(d.title)+'</title><desc>'+esc(d.source)+'</desc>','<rect width="100%" height="100%" fill="'+bg+'"/>']
 function label(x,y,s,size=20,color=ink,b=false,anchor='start',room=W-60,halo=false){
   check(length(s,size)<=room,'Shorten or reflow: '+s)
   o.push('<text x="'+x+'" y="'+y+'" font-weight="'+(b?700:400)+'" font-size="'+size+'" fill="'+color+'" text-anchor="'+anchor+'" '+(halo?'paint-order="stroke" stroke="'+bg+'" stroke-width="5" stroke-linejoin="round"':'')+'>'+esc(s)+'</text>')
 }
 function rule(x,y,X,Y,col,width){o.push('<line x1="'+x+'" y1="'+y+'" x2="'+X+'" y2="'+Y+'" stroke="'+col+'" stroke-width="'+width+'"/>')}
 label(30,39,d.number,20,note);label(30,84,d.title,wide?30:28,ink,true)
 if(wide){
   check(d.key&&d.keyLabel&&d.keyNote,'Leading plate needs a key with context')
   label(30,244,d.key,66,accent,true,'start',262)
   if(d.keyUnit)label(35+length(d.key,62),244,d.keyUnit,23,accent,true,'start',265-length(d.key,62))
   label(32,289,d.keyLabel,21,ink,true,'start',275)
   label(32,321,d.keyNote,19,note,false,'start',275)
   const rows=d.rows
   check(rows?.length>=3&&rows.length<=5&&rows.every(r=>r.length===rows[0].length),'Expected 3–5 complete rows including a header')
   const widths=d.widths||rows[0].map(()=>1),total=widths.reduce((a,b)=>a+b)
   check(widths.length===rows[0].length&&widths.every(v=>Number.isFinite(v)&&v>0),'Check column widths')
   const top=444,h=(635-top)/rows.length
   rows.forEach((r,j)=>{
     const y=top+h*j
     rule(30,y,1122,y,j?'#C3C3C3':ink,j?1:1.6)
     let x=30
     r.forEach((v,i)=>{
       const w=1092*widths[i]/total
       label(i?x+w-6:x+6,y+h/2+7,v,j?20.2:19.3,ink,!j||!i||j===d.totalRow,i?'end':'start',w-10)
       x+=w
     })
   })
   rule(30,635,1122,635,ink,1.45)
 }
 const post=d.suffix||'',dp=d.decimals??1
 const format=n=>n.toFixed(dp).replace('-','−')+post
 const endWidth=Math.max(...ss.map(a=>length(a.name+'  '+format(a.values.at(-1)),20)))+30
 const x0=(wide?318:26)+Math.max(...ticks.map(v=>length(v+post,18)))+25
 const x1=W-30-endWidth, y0=wide?373:352,y1=wide?148:144
 const step=(x1-x0)/(t.length-1),X=i=>x0+i*step,Y=v=>y0-(v-lo)/(hi-lo)*(y0-y1)
 for(const k of ticks){
   rule(x0,Y(k),x1,Y(k),k===0?'#909090':'#C9C9C9',k===0?1.45:1)
   label(x0-16,Y(k)+6,(k+post).replace('-','−'),18,note,false,'end')
 }
 t.forEach((a,i)=>label(X(i),y0+(wide?38:36),a,18.5,note,false,'middle',step-6))
 const endYs=ss.map(a=>Y(a.values.at(-1)))
 if(endYs.length===2&&Math.abs(endYs[1]-endYs[0])<33){
   const mid=(endYs[0]+endYs[1])/2,sign=endYs[0]>endYs[1]?1:-1
   endYs[0]=mid+17*sign;endYs[1]=mid-17*sign
 }
 ss.forEach((a,j)=>{
   const col=j?(d.mono?'#737373':'#83B809'):ink
   o.push('<polyline fill="none" stroke="'+col+'" stroke-width="3.6" points="'+a.values.map((v,i)=>X(i)+','+Y(v)).join(' ')+'"/>')
   a.values.forEach((v,i)=>{
     const x=X(i),y=Y(v)
     const same=ss.length>1&&v===ss[1-j].values[i]
     // At a shared point draw one marker, but retain both named end labels.
     if(same&&j&&i!==t.length-1)return
     if(j&&same)o.push('<circle cx="'+x+'" cy="'+y+'" r="8" fill="none" stroke="'+green+'" stroke-width="2.5"/>')
     else if(j)o.push('<rect x="'+(x-5.6)+'" y="'+(y-5.6)+'" width="11.2" height="11.2" fill="'+green+'"/>')
     else o.push('<circle cx="'+x+'" cy="'+y+'" r="5.8" fill="'+ink+'"/>')
     if(i===t.length-1){
       if(Math.abs(endYs[j]-y)>2)rule(x+6,y,x+22,endYs[j],col,1.35)
       label(x+28,endYs[j]+7,a.name+'  '+format(v),20,ink,true,'start',endWidth)
     }else if((d.show||[]).includes(i)){
       const higher=ss.length===1||v>=ss[1-j].values[i]
       const yy=y+(higher?-16:27)
       check(yy<y0+21,'Move a low label away from the axis')
       label(x,yy,format(v),19.5,ink,true,'middle',step-5,true)
     }
   })
 })
 label(30,H-24,d.source,18,note)
 return o.join('\n')+'\n</svg>'
}
if(process.argv[1]&&import.meta.url===pathToFileURL(process.argv[1]).href){
 const [src,out]=process.argv.slice(2)
 check(src&&out?.endsWith('.svg'),'node series.mjs data.json output.svg')
 fs.writeFileSync(out,render(JSON.parse(fs.readFileSync(src,'utf8'))),{flag:'wx'})
}
