// One print exhibit with its source, supporting table and numeric series.
// Run with Node.js. The original JSON stays beside the revision files.
import fs from 'node:fs'
import {pathToFileURL} from 'node:url'
const esc = value => String(value).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
function check(ok,msg){if(!ok) throw new Error(msg)}
const measure=(s,px)=>[...String(s)].reduce((a,c)=>a+(c.charCodeAt(0)<128?.59:1)*px,0)
export function exhibit(d){
 const {title,number,key,labels,rows,source,chart:c}=d
 check([title,number,key,source,c?.label].every(x=>typeof x==='string'&&x.trim()),'需要题名、图号、关键值、数据标签和来源')
 check(Array.isArray(labels)&&labels.length===2&&labels.every(x=>typeof x==='string'&&x.trim()),'关键值说明用两行')
 check(rows?.length>=2&&rows.length<=8&&rows[0].length>=2&&rows.every(r=>r.length===rows[0].length),'表头、行数或列数有误')
 const count=c.type==='bar'?c.items?.length:c.points?.length
 const valid=i=>Number.isInteger(i)&&i>=0&&i<count
 check(c.highlight==null||valid(c.highlight),'高亮索引越界')
 check(c.show==null||(Array.isArray(c.show)&&c.show.every(valid)),'标注索引越界')
 check(d.totalRow==null||(Number.isInteger(d.totalRow)&&d.totalRow>0&&d.totalRow<rows.length),'合计行索引越界')
 const weights=d.widths??rows[0].map(()=>1)
 check(weights.length===rows[0].length&&weights.every(x=>Number.isFinite(x)&&x>0)&&Number.isFinite(weights.reduce((a,b)=>a+b)),'列宽有误')
 const color='#111111',green=d.mono?'#272B29':'#94CE0C',muted='#4C4C4C'
 const o=['<svg xmlns="http://www.w3.org/2000/svg" width="1152" height="696" viewBox="0 0 1152 696" font-family="Arial,Hiragino Sans GB,Microsoft YaHei,Noto Sans CJK SC,sans-serif">','<title>'+esc(title)+'</title>','<desc>'+esc(source)+'</desc>']
 function txt(x,y,s,fs=20,fill=color,bold=false,anchor='start',width=1120){
   check(measure(s,fs)<width+1,'请精简超宽内容或调整列宽 '+s)
   o.push('<text x="'+x+'" y="'+y+'" font-size="'+fs+'" text-anchor="'+anchor+'" fill="'+fill+'" font-weight="'+(bold?700:400)+'">'+esc(s)+'</text>')
 }
 function line(x,y,x2,y2,col='#C5C9C4',sw=1){o.push('<line x1="'+x+'" y1="'+y+'" x2="'+x2+'" y2="'+y2+'" stroke="'+col+'" stroke-width="'+sw+'"/>')}
 function rect(x,y,w,h,col){o.push('<rect x="'+x+'" y="'+y+'" width="'+w+'" height="'+h+'" fill="'+col+'"/>')}
 rect(0,0,1152,696,'#FFFFFF')
 txt(30,39,number,20,muted);txt(30,84,title,30,color,true)
 const y0=rows.length>5?354:436,center=(127+y0)/2
 const big=Math.min(66,Math.floor(269/measure(key,1)))
 check(big>=34,'关键值太长，请把单位写在下一行')
 txt(30,center-9,key,big,d.keyAccent===true&&!d.mono?'#70A500':color,true,'start',276)
 txt(32,center+34,labels[0],21,color,true,'start',274)
 txt(32,center+66,labels[1],19,muted,false,'start',274)
 txt(320,134,c.label,18.5,muted,false,'start',795)
 if(c.type==='bar'){
   check(c.items?.length>=2&&c.items.length<=5&&c.items.every(p=>typeof p?.name==='string'&&p.name.trim()&&Number.isFinite(p.value)&&p.value>=0),'横条图需要 2–5 个有名称的非负数')
   const hi=Math.max(...c.items.map(p=>p.value))
   check(hi>0,'没有可比较的正数')
   const step=(y0-166)/c.items.length
   c.items.forEach((p,i)=>{
     const y=150+(i+.5)*step
     txt(320,y+7,p.name,20,color,i===c.highlight,'start',178)
     rect(513,y-10,460*p.value/hi,20,i===c.highlight?green:'#272B29')
     txt(1117,y+7,p.value+(c.suffix||''),20,color,i===c.highlight,'end',128)
   })
 }else if(c.type==='line'){
   check(typeof c.xLabel==='string'&&c.xLabel.trim(),'请补充横轴名称')
   const pts=c.points
   check(pts?.length>=2&&pts.every(([x,y],i)=>Number.isFinite(x)&&Number.isFinite(y)&&(i===0||x>pts[i-1][0])),'数值横轴须严格递增')
   check(Array.isArray(c.ticks)&&c.ticks.length>=2&&c.ticks.length<=6&&c.ticks.every((v,i)=>Number.isFinite(v)&&(!i||v>c.ticks[i-1])),'纵轴至少两个递增刻度')
   const lo=c.ticks[0],hi=c.ticks.at(-1),last=pts.at(-1)[0],first=pts[0][0]
   const X=x=>410+(x-first)*650/(last-first),Y=y=>y0-74-(y-lo)*(y0-252)/(hi-lo)
   for(const v of c.ticks){line(410,Y(v),1060,Y(v),v===0?'#858D88':'#CACACA');txt(395,Y(v)+6,v+(c.suffix||''),17,muted,false,'end',90)}
   pts.forEach(([x,y],i)=>{
     check(lo<=y&&y<=hi,'纵轴未覆盖数据')
     const xx=X(x),yy=Y(y),sel=c.highlight===i
     if(i)line(X(pts[i-1][0]),Y(pts[i-1][1]),xx,yy,color,2.5)
     if(sel)line(xx,yy,xx,y0-74,d.mono?muted:'#6A951B',1)
     o.push('<circle cx="'+xx+'" cy="'+yy+'" r="'+(sel?8:4.5)+'" fill="'+(sel?green:color)+'"/>')
     if(c.show?.includes(i)||sel){txt(xx,y0-46,x+(c.xSuffix||''),17,muted,false,'middle',105);txt(xx,yy-16,y+(c.suffix||''),19,color,true,'middle',110)}
   })
   txt(734,y0-14,c.xLabel,17,muted,false,'middle',718)
 }else throw new Error('图型须为 bar 或 line')
 const step=(635-y0)/rows.length,total=weights.reduce((a,b)=>a+b)
 rows.forEach((row,j)=>{
   const top=y0+j*step
   let x=30
   line(30,top,1122,top,j===0||j===d.totalRow?color:'#C3C6C4',j===0?1.6:1)
   row.forEach((v,k)=>{
     const width=1092*weights[k]/total,sz=j===0?19:20
     txt(k?x+width-6:x+6,top+step/2+7,v,sz,color,j===0||k===0||j===d.totalRow,k?'end':'start',width-12)
     x+=width
   })
 })
 line(30,635,1122,635,color,1.45);txt(30,672,source,18,muted,false,'start',1092)
 return o.join('\n')+'\n</svg>'
}
if(process.argv[1]&&import.meta.url===pathToFileURL(process.argv[1]).href){
 const [src,target]=process.argv.slice(2)
 check(src&&target?.endsWith('.svg'),'node plate.mjs data.json new.svg')
 fs.writeFileSync(target,exhibit(JSON.parse(fs.readFileSync(src,'utf8'))),{flag:'wx'})
}
