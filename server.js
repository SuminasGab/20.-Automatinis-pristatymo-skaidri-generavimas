const fs = require('node:fs');
if (fs.existsSync(require('node:path').join(__dirname,'.env'))) process.loadEnvFile(require('node:path').join(__dirname,'.env'));
const express = require('express');
const PptxGenJS = require('pptxgenjs');
const path = require('path');
const app = express();
app.disable('x-powered-by');
const beta=process.env.BETA_MODE==='1';
if(beta && (process.env.AI_PROVIDER!=='ollama'))throw Error('Beta requires local Ollama');
const localHttps = process.env.LOCAL_HTTPS === '1';
const publicHost = process.env.PUBLIC_HOST || '';
app.set('localHttps', localHttps || !!publicHost);
const allowedHosts = new Set(['127.0.0.1:3000','localhost:3000']);
if (publicHost) allowedHosts.add(publicHost);
const localScheme = localHttps ? 'https://' : 'http://';
app.use((req,res,next)=>{
 res.set({'X-Content-Type-Options':'nosniff','X-Frame-Options':'DENY','Referrer-Policy':'no-referrer','Cross-Origin-Resource-Policy':'same-origin','Content-Security-Policy':"default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' https://upload.wikimedia.org data: blob:; connect-src 'self'; object-src 'none'; base-uri 'none'; frame-ancestors 'none'; form-action 'self'"});
 if(!allowedHosts.has(req.headers.host))return res.status(403).json({error:'Host not allowed'});
 if(req.path.startsWith('/api/')){
 res.set('Cache-Control','no-store');
  if((req.headers.origin && req.headers.origin !== (req.headers.host === publicHost ? 'https://' : localScheme) + req.headers.host)||req.headers['sec-fetch-site']==='cross-site')return res.status(403).json({error:'Origin not allowed'}); if((req.headers.origin && req.headers.origin !== (req.headers.host === publicHost ? 'https://' : localScheme) + req.headers.host)||req.headers['sec-fetch-site']==='cross-site')return res.status(403).json({error:'Origin not allowed'});
 if(req.method==='POST'&&!req.is('application/json'))return res.status(415).json({error:'JSON required'});
 }
 next();
});
const limits=new Map();
app.use('/api',(req,res,next)=>{res.set('Cache-Control','no-store');next();});
app.use('/api',(req,res,next)=>{
 const route=req.path.split('/')[1]; const max=({progress:600,photo:90,generate:8,regenerate:30,export:12,cancel:30})[route]||30;
 const k=['progress','photo','generate','regenerate','export','cancel'].includes(route)?route:'other'; const now=Date.now(); let entry=limits.get(k);
 if(!entry||now-entry.start>=60000){entry={start:now,count:0};limits.set(k,entry);}
 if(++entry.count>max){res.set('Retry-After','60');return res.status(429).json({error:'Too many requests; wait one minute'});}
 next();
});
const active={ai:0,export:0,photo:0};
function guard(group,max){return (req,res,next)=>{if(active[group]>=max)return res.status(429).json({error:'Server busy; try again later'});active[group]++;let released=false;const release=()=>{if(!released){released=true;active[group]--;}};res.once('finish',release);res.once('close',release);next();};}
app.use(express.json({limit:'150kb'}));
app.use('/api',(req,res,next)=>{if(req.method==='POST'&&(!req.body||typeof req.body!=='object'||Array.isArray(req.body)))return res.status(400).json({error:'Invalid JSON object'});next();});
app.use(express.static(path.join(__dirname,'public'),{dotfiles:'deny'}));
const {entitlement,styles:freeStyles,required,charge}=require('./accounts')(app,active);
const userLimits=new Map();
app.use('/api',(req,res,next)=>{
 if(!req.user)return next();
 const now=Date.now(), k=req.user.id; let e=userLimits.get(k);
 if(!e||now-e.start>=60000){e={start:now,count:0};userLimits.set(k,e);}
 if(++e.count>120)return res.status(429).json({error:'Account request limit'});
 next();
});
setInterval(()=>{for(const [k,e] of userLimits)if(Date.now()-e.start>=60000)userLimits.delete(k);},60000).unref();
const upgradeRequired = res => res.status(403).json({error:'Premium required / Reikalingas Premium'});
const models = ['qwen2.5:7b','qwen3:4b'];
const valid = s => s && typeof s.title === 'string' && Array.isArray(s.points) && s.points.every(p=>typeof p==='string');
const cleanTitle = t => String(t||'').trim().replace(/^(?:\s*(?:slide|skaidrė)\s*)?\d+\s*[.):-]?\s*/i,'').trim();
const key = t => cleanTitle(t).toLowerCase().replace(/[^\p{L}\p{N}]/gu,'');
const goodTitle = t => /\p{L}{3}/u.test(cleanTitle(t));
const jobs = new Map();
const palettes={ocean:'167C9D',forest:'27865C',sunset:'C66A36',violet:'7855B8',graphite:'777777',sand:'A17B45',ice:'527DA8'};
const photoStop=new Set('the and for with from image photo photography illustration diagram of in on a an kaip yra apie svarba ateities'.split(' '));
const photoWords=v=>[...new Set(String(v).toLowerCase().match(/[\p{L}\p{N}]{3,}/gu)||[])].filter(w=>!photoStop.has(w));
const topicRules=[[/saulės sistem|solar system/i,'solar system planets'],[/saulės energ|solar energy|solar power/i,'solar panels photovoltaic'],[/saulė|saulės švies|\bsun\b/i,'Sun star photosphere'],[/žemės planet|planet earth/i,'Earth planet globe'],[/vėjo energ|wind energy/i,'wind turbines'],[/ugnikaln|volcano/i,'volcano eruption'],[/vandenyn|ocean/i,'ocean sea'],[/dykum|desert/i,'desert dunes'],[/mišk|forest/i,'forest trees'],[/mars|jupiter|saturn/i,null]];
app.get('/api/photo',(req,res,next)=>beta&&!req.user?res.sendStatus(401):next(),guard('photo',3),async(req,res)=>{
 const title=String(req.query.title||'').slice(0,120), query=String(req.query.q||'').slice(0,120);
 const rule=topicRules.find(([re])=>re.test(title));const mapped=rule?.[1];
 const primary=mapped||query||title, words=photoWords(primary);
 const queries=[primary,words.slice(0,3).join(' '),words.slice(0,2).join(' '),title].filter(Boolean);
 const attempts=[], candidates=[], seen=new Set();
 for(const q of [...new Set(queries)].slice(0,4)){
 try{
 const url=new URL('https://commons.wikimedia.org/w/api.php');
 url.search=new URLSearchParams({action:'query',generator:'search',gsrsearch:q,gsrnamespace:'6',gsrlimit:'20',prop:'imageinfo',iiprop:'url|extmetadata|mime|size',iiurlwidth:'800',format:'json',formatversion:'2'});
 const r=await fetch(url,{headers:{'User-Agent':'SlidivoAI/6.1.2 (local educational tool)'},signal:AbortSignal.timeout(10000),redirect:'error'});
 if(!r.ok)throw Error('HTTP '+r.status);const data=await r.json();if(data.error)throw Error(data.error.info||data.error.code);
 for(const p of data.query?.pages||[]){const i=p.imageinfo?.[0],m=i?.extmetadata||{},license=m.LicenseShortName?.value||'',name=String(p.title||'').toLowerCase();
 if(!i||!/^image\/(jpeg|png)$/.test(i.mime)||!(/^(CC BY|CC0|Public domain)/i.test(license)))continue;
 const matched=words.filter(w=>name.includes(w));if(!matched.length||matched.length<Math.min(2,words.length)&&!name.includes(words[0]))continue;
 if(mapped&&/portrait|president|minister|meeting|flag|logo/.test(name))continue;
 const photo=i.thumburl||i.url;if(!photo||!/^https:\/\/upload\.wikimedia\.org\//i.test(photo)||seen.has(photo))continue;
 if(!/^https:\/\/commons\.wikimedia\.org\//i.test(i.descriptionurl||''))continue;
 seen.add(photo);candidates.push({photo,source:i.descriptionurl,license,author:(m.Artist?.value||'').replace(/<[^>]*>/g,'').slice(0,180),score:matched.length*10-(p.index||20)*.1});
 }
 if(candidates.length>=8)break;
 }catch(e){attempts.push(q+': '+e.message);}
 }
 candidates.sort((a,b)=>b.score-a.score);const results=candidates.slice(0,12).map(({score,...v})=>v);
 if(results.length)return res.json({...results[0],candidates:results});
 console.warn('Wikimedia:',attempts.join('; ')||'No relevant image',title);res.json({error:'No relevant licensed image'});
});
function extractCharts(text){return text.split(/\n\s*\n/).flatMap(block=>{const rows=[...block.matchAll(/(\d{4})\s+(?:metais|m\.?)\s*[–—:-]?\s*(?:sudaro\s+)?(\d+(?:[.,]\d+)?)\s*(?:%|procent\p{L}*)/giu)].map(m=>({label:m[1],value:Number(m[2].replace(',','.'))}));if(rows.length>=3)return [{type:'line',rows,source:block}];const pairs=[...block.matchAll(/(?:^|[,.;])\s*([^,.;\n–—]{2,65}?)\s*(?:sudaro|[–—:])\s*(\d+(?:[.,]\d+)?)\s*(?:%|procent\p{L}*)/giu)].map(m=>({label:m[1].trim(),value:Number(m[2].replace(',','.'))}));return pairs.length>=3?[{type:Math.abs(pairs.reduce((a,b)=>a+b.value,0)-100)<.01?'pie':'bar',rows:pairs,source:block}]:[];});}

app.get('/api/progress/:id',(req,res)=>res.json((jobs.get(req.params.id)?.owner===req.user?.id?jobs.get(req.params.id)?.state:null)||{done:0,phase:'waiting'}));
app.post('/api/cancel/:id',(req,res)=>{if(req.user&&jobs.get(req.params.id)?.owner===req.user.id)jobs.get(req.params.id).controller.abort();res.json({ok:true});});
const slideSchema={type:'object',properties:{title:{type:'string'},points:{type:'array',items:{type:'string'},minItems:1,maxItems:3},notes:{type:'string'},photoQuery:{type:'string'}},required:['title','points','notes','photoQuery']};
const provider=process.env.AI_PROVIDER||'ollama';
const cloudModel=process.env.OPENROUTER_MODEL||'openrouter/free';
if(!['ollama','openrouter'].includes(provider)) throw Error('Invalid AI_PROVIDER');
if(provider==='openrouter'&&(!process.env.OPENROUTER_API_KEY||!(cloudModel==='openrouter/free'||cloudModel.endsWith(':free')))) throw Error('OpenRouter requires a key and a free model');
const usage={requests:0,inputTokens:0,outputTokens:0,reportedCostUSD:0};
console.log('AI provider:',provider,provider==='openrouter'?cloudModel:'local');
async function askCloud(instruction,data,signal,attempt,schema){
 usage.requests++;
 const r=await fetch('https://openrouter.ai/api/v1/chat/completions',{method:'POST',redirect:'error',headers:{Authorization:'Bearer '+process.env.OPENROUTER_API_KEY,'Content-Type':'application/json'},body:JSON.stringify({model:cloudModel,stream:false,temperature:attempt?0:.1,max_tokens:attempt?4096:3072,messages:[{role:'system',content:instruction+' Return only a JSON object. '+(schema?'JSON schema: '+JSON.stringify(schema):'')},{role:'user',content:JSON.stringify(data)}]}),signal:AbortSignal.any([signal,AbortSignal.timeout(240000)])});
 if(!r.ok)throw Error('OpenRouter HTTP '+r.status);
 const result=await r.json(); const u=result.usage||{};
 usage.inputTokens+=Number(u.prompt_tokens)||0;usage.outputTokens+=Number(u.completion_tokens)||0;usage.reportedCostUSD+=Number(u.cost)||0;
 console.log('Cloud AI usage (since restart):',JSON.stringify(usage));
 const c=result.choices?.[0];if(!c||c.finish_reason==='length'||typeof c.message?.content!=='string')throw Error('Invalid or incomplete cloud AI response');
 return JSON.parse(c.message.content.trim().replace(/^```(?:json)?\s*/i,'').replace(/\s*```$/,''));
}
async function ask(model,instruction,data,signal,attempt=0,schema=null){
 if(provider==='openrouter')return askCloud(instruction,data,signal,attempt,schema);
 const r=await fetch('http://127.0.0.1:11434/api/chat',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({model,stream:false,think:false,format:schema||'json',messages:[{role:'system',content:instruction},{role:'user',content:JSON.stringify(data)}],options:{temperature:attempt?0:.1,num_predict:attempt?4096:3072,num_ctx:16384}}),signal:AbortSignal.any([signal,AbortSignal.timeout(240000)])});
 if(!r.ok)throw Error('Ollama HTTP '+r.status);const result=await r.json();if(result.done_reason==='length')throw Error('AI output token limit');return JSON.parse(result.message.content);
}
function relevantNotes(text,title){
 const blocks=text.split(/\n\s*\n/).filter(x=>x.trim());const words=title.toLowerCase().match(/[\p{L}\p{N}]{4,}/gu)||[];
 const ranked=blocks.map((b,i)=>({i,score:words.reduce((n,w)=>n+(b.toLowerCase().includes(w)?1:0),0)})).sort((a,b)=>b.score-a.score||a.i-b.i);
 if(!ranked[0]?.score)return text.slice(0,6000);
 const ids=new Set();for(const {i} of ranked.slice(0,4)){for(const j of [i-1,i,i+1])if(j>=0&&j<blocks.length)ids.add(j);}
 return [...ids].sort((a,b)=>a-b).map(i=>blocks[i]).join('\n\n').slice(0,6000);
}
app.post('/api/generate',required,guard('ai',1),async(req,res)=>{
 const {text,count,language,model,jobId}=req.body;
 if(Number.isInteger(count)&&count>entitlement(req).maxSlides)return upgradeRequired(res);
 if(typeof text!=='string'||!text.trim()||text.length>20000||!Number.isInteger(count)||count<3||count>20||!models.includes(model))return res.status(400).json({error:'Invalid input'});
 if(typeof jobId!=='string'||!/^[0-9a-f-]{36}$/i.test(jobId)||jobs.has(jobId)||!['lt','en'].includes(language))return res.status(400).json({error:'Invalid job or language'});
 if(!charge(req,res))return;
 const controller=new AbortController(), job={owner:req.user.id,controller,state:{done:0,phase:'plan'}};if(jobId)jobs.set(jobId,job);
 res.on('close',()=>{if(!res.writableEnded)controller.abort();});
 try{
 const lang=language==='en'?'English':'Lithuanian';let plan=[];
 for(let attempt=0;attempt<3&&plan.length!==count;attempt++){
 try{const d=await ask(model,`Plan exactly ${count} distinct short slide titles in ${lang}. First cover, last summary. No numbering. Use notes only.`,{notes:text},controller.signal,attempt,{type:'object',properties:{titles:{type:'array',items:{type:'string'},minItems:count,maxItems:count}},required:['titles']});
 const next=[];for(const raw of Array.isArray(d.titles)?d.titles:[]){if(typeof raw==='string'&&goodTitle(raw)&&!next.some(t=>key(t)===key(raw)))next.push(cleanTitle(raw));}if(next.length>plan.length)plan=next.slice(0,count);
 }catch(e){if(controller.signal.aborted)throw e;console.warn('AI plan retry:',e.message);}

 }
 if(plan.length!==count)throw Error('AI planas: '+plan.length+'/'+count+'. Bandyk kitą modelį arba papildyk konspektą.');
 plan[count-1]=lang==='English'?'Conclusions':'Išvados'; if(plan.slice(0,-1).some(t=>key(t)===key(plan[count-1])))plan[count-1]=lang==='English'?'Final takeaways':'Baigiamosios įžvalgos';
 const slides=[];job.state.phase='slides';
 for(let start=0;start<count;start+=2){
 const titles=plan.slice(start,start+2),found=new Map();controller.signal.throwIfAborted();
 try{const d=await ask(model,`Write one slide per supplied title in ${lang}. Copy titles exactly. Use only notes. Each slide: 1–3 points, each under 150 characters; notes under 250 characters; photoQuery 2–5 English words. Never repeat text.`,{topics:titles.map(title=>({title,notes:relevantNotes(text,title)}))},controller.signal,0,{type:'object',properties:{slides:{type:'array',items:slideSchema,minItems:titles.length,maxItems:titles.length}},required:['slides']});
 for(const t of titles){const x=(Array.isArray(d.slides)?d.slides:[]).find(x=>valid(x)&&key(x.title)===key(t)&&x.points.some(p=>p.trim()));if(x)found.set(t,x);}
 }catch(e){if(controller.signal.aborted)throw e;console.warn('AI batch retry:',e.message);}
 for(const t of titles){controller.signal.throwIfAborted();let x=found.get(t);
 for(let attempt=0;!x&&attempt<2;attempt++){try{const d=await ask(model,`Write exactly one slide in ${lang}. Use only supplied notes. Copy title. Give 1–3 short points under 150 characters, notes under 250 characters and 2–5 English photo keywords.`,{title:t,notes:relevantNotes(text,t).slice(0,attempt?3500:6000)},controller.signal,attempt,slideSchema);if(valid(d)&&d.points.some(p=>p.trim()))x=d;}catch(e){if(controller.signal.aborted)throw e;console.warn('AI single retry:',e.message);}}
 if(!x){const words=t.toLowerCase().match(/[\p{L}]{4,}/gu)||[];const sentences=text.split(/\n+|(?<=[.!?])\s+/).map(v=>v.trim()).filter(v=>v.length>=25&&!/^#|^\*\*/.test(v));const ranked=sentences.map(v=>({v,score:words.filter(w=>v.toLowerCase().includes(w)).length})).filter(v=>v.score>0).sort((a,b)=>b.score-a.score);if(!ranked.length)throw Error('AI turinio klaida: '+t+' ('+slides.length+'/'+count+')');x={points:ranked.slice(0,3).map(v=>v.v),notes:ranked.slice(0,3).map(v=>v.v).join(' '),photoQuery:t};console.warn('Source-text fallback:',t);}
 const i=slides.length;slides.push({title:t.slice(0,100),notes:typeof x.notes==='string'?x.notes.slice(0,1200):x.points.join(' '),photoQuery:typeof x.photoQuery==='string'?x.photoQuery.slice(0,120):t,points:x.points.filter(p=>p.trim()).slice(0,i===0?1:3).map(p=>p.slice(0,180))});job.state.done=slides.length;console.log(`Slidivo: ${slides.length}/${count}`);
 }
 }
 for(const chart of extractCharts(text)){const words=chart.source.toLowerCase();const candidates=slides.slice(1,-1).filter(s=>!s.chart).map(s=>({s,score:s.title.toLowerCase().split(/\s+/).filter(w=>w.length>3&&words.includes(w)).length})).sort((a,b)=>b.score-a.score);if(candidates[0]?.score)candidates[0].s.chart={type:chart.type,rows:chart.rows,illustrative:/hipotet|mokom|illustrative|hypothetical/i.test(chart.source)};}
 job.state.phase='done';res.json({slides});
 }catch(e){job.state.phase='error';if(!res.headersSent)res.status(500).json({error:controller.signal.aborted?'Generavimas atšauktas':'AI generation failed / Generavimas nepavyko'});}finally{if(jobId)setTimeout(()=>jobs.delete(jobId),60000).unref();}
});
app.post('/api/regenerate', required, guard('ai', 1), async (req, res) => {
  if (req.user?.plan !== 'premium') {
    return upgradeRequired(res);
  }

  const { text, model, language, title } = req.body;

  if (
    !models.includes(model) ||
    typeof text !== 'string' ||
    !text.trim() ||
    text.length > 20000 ||
    typeof title !== 'string' ||
    title.length > 200 ||
    !['lt', 'en'].includes(language)
  ) {
    return res.status(400).json({ error: 'Invalid input' });
  }

  if (!charge(req, res)) return;

  const schema = {
    type: 'object',
    properties: {
      title: { type: 'string' },
      points: {
        type: 'array',
        items: { type: 'string' },
        minItems: 1,
        maxItems: 3
      }
    },
    required: ['title', 'points']
  };

  const lang = language === 'en' ? 'English' : 'Lithuanian';
  const signal = AbortSignal.timeout(240000);

  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      const d = await ask(
        model,
        `Rewrite one slide in ${lang}. Use only supplied notes.
         Return a title and 1-3 short, non-empty points.`,
        { title, notes: text },
        signal,
        attempt,
        schema
      );

      if (!valid(d) || !goodTitle(d.title)) {
        throw Error('Invalid AI response');
      }

      const points = d.points
        .map(p => p.trim())
        .filter(Boolean)
        .slice(0, 3)
        .map(p => p.slice(0, 180));

      if (!points.length) {
        throw Error('Empty AI response');
      }

      return res.json({
        title: cleanTitle(d.title).slice(0, 100),
        points
      });

    } catch (e) {
      console.warn('Regenerate retry:', attempt + 1, e.message);
      if (signal.aborted) break;
    }
  }

  return res.status(500).json({
    error: 'AI regeneration failed / Skaidrės perrašymas nepavyko'
  });
});
// Only fetch Wikimedia-hosted raster images; never follow redirects to arbitrary hosts.
async function exportPhoto(url){
 const u=new URL(url); if(u.origin!=='https://upload.wikimedia.org'||u.username||u.password)throw Error('Unsupported photo host');
 const r=await fetch(u,{redirect:'error',signal:AbortSignal.timeout(15000),headers:{'User-Agent':'SlidivoAI/6.0.3 (local presentation editor)'}});
 if(!r.ok)throw Error('Image HTTP '+r.status);
 const type=(r.headers.get('content-type')||'').split(';')[0];
 if(!['image/jpeg','image/png'].includes(type))throw Error('PowerPoint supports JPG/PNG here');
 const chunks=[];let size=0;for await(const chunk of r.body){size+=chunk.length;if(size>8*1024*1024)throw Error('Image exceeds 8 MB');chunks.push(Buffer.from(chunk));}
 const b=Buffer.concat(chunks);if(type==='image/png'&&!b.subarray(0,8).equals(Buffer.from([137,80,78,71,13,10,26,10])))throw Error('Invalid PNG');if(type==='image/jpeg'&&(b[0]!==255||b[1]!==216))throw Error('Invalid JPEG');
 const {imageSize}=require('image-size'); const {width,height}=imageSize(b); if(!width||!height||width>12000||height>12000||width*height>40000000)throw Error('Invalid image dimensions'); return {data:'data:'+type+';base64,'+b.toString('base64'),width,height};
}
app.post('/api/export',required,guard('export',1),async(req,res)=>{
 try{
 const {slides,theme,style,accent:customAccent}=req.body;
 if(req.user?.plan!=='premium' && ((Array.isArray(slides)&&slides.length>10)||(style&&!freeStyles.includes(style))||(Array.isArray(slides)&&slides.some(s=>s?.chart))))return upgradeRequired(res);
 if(!Array.isArray(slides)||!slides.length||slides.length>20||!slides.every(s=>valid(s)&&s.title.length<=500&&s.points.length<=20&&s.points.every(p=>p.length<=2000)&&(!s.chart||(Array.isArray(s.chart.rows)&&s.chart.rows.length<=50&&s.chart.rows.every(r=>r&&typeof r.label==='string'&&r.label.length<=500&&Number.isFinite(r.value))))&&(!s.photo||(typeof s.photo==='string'&&s.photo.length<=2048)))) return res.status(400).json({error:'Invalid slides'});
 const dark=theme==='dark', bg=dark?'111113':'FFFFFF', fg=dark?'FFFFFF':'111113', muted=dark?'AAAAAA':'666666'; const accent=/^[0-9a-f]{6}$/i.test(customAccent||'')?customAccent:style==='editorial'?(dark?'E8C69A':'80552D'):style==='studio'?(dark?'9BBEFF':'245AC5'):fg;
 const pptx=new PptxGenJS(); pptx.layout='LAYOUT_WIDE'; pptx.author='Slidivo AI';
 for(const [i,s] of slides.entries()){
 const slide=pptx.addSlide(); slide.background={color:bg};
 slide.addText(`SLIDIVO  /  ${String(i+1).padStart(2,'0')}`,{x:.65,y:.35,w:12,h:.35,fontSize:11,color:muted});
 const layout=s.layout||'list';
 const photo=layout==='photo'&&s.photo;
 const split=layout==='split';
 const center=['cover','focus','quote'].includes(layout);
 const cards=layout==='cards';
 const shape=pptx.ShapeType; slide.addShape(shape.rect,{x:.7,y:.82,w:1.05,h:.055,line:{color:accent,transparency:100},fill:{color:accent}});
 if(layout==='summary') slide.addShape(shape.line,{x:.7,y:.9,w:11.9,h:0,line:{color:muted,width:1}});
 if(center) slide.addShape(shape.ellipse,{x:10.7,y:5.5,w:1.2,h:1.2,fill:{color:bg,transparency:100},line:{color:accent,width:1.5}});
 slide.addText(s.title.slice(0,100),{x:.7,y:split?2:1,w:photo?6.0:split?4.7:11.9,h:split?3:1.35,fontSize:center?40:32,align:layout==='focus'?'center':'left',bold:true,color:fg,fit:'shrink',fontFace:style==='editorial'?'Georgia':'Arial'});
 s.points.slice(0,4).forEach((p,j)=>{
 const px=cards?.8+(j%2)*6.05:split?5.8:.85;
 const py=cards?2.45+Math.floor(j/2)*1.65:split?1.5+j*1.1:2.55+j*.95;
 const w=photo?6.0:s.chart?5.5:cards?5.7:split?6.7:11.6;
 if(cards) slide.addShape(shape.roundRect,{x:px,y:py,w,h:1.4,rectRadius:.15,fill:{color:dark?'29292B':'F1F1F3'},line:{color:dark?'29292B':'F1F1F3'}});
 slide.addText((layout==='steps'?`${j+1}. `:'')+p.slice(0,180),{x:px+(cards?.2:0),y:py,w:w-(cards?.4:0),h:cards?1.4:.85,fontSize:cards?20:22,color:fg,bullet:layout==='list'||layout==='summary'||split,align:layout==='focus'?'center':'left',fit:'shrink',fontFace:style==='editorial'?'Georgia':'Arial'});
 });
 if(photo){let data;try{data=await exportPhoto(s.photo);}catch(e){throw Error(`Slide ${i+1}: photo export failed: ${e.message}`);}const scale=Math.min(5.4/data.width,4.7/data.height);const w=data.width*scale,h=data.height*scale;slide.addImage({data:data.data,x:7.15+(5.4-w)/2,y:1.5+(4.7-h)/2,w,h});slide.addText([s.author,s.license,s.source].filter(Boolean).join(' · ').slice(0,350),{x:7.15,y:6.25,w:5.4,h:.5,fontSize:8,color:muted,fit:'shrink'});}
 if(s.notes)slide.addNotes(String(s.notes).slice(0,1200));
 if(s.chart?.rows?.length>=3){const rows=s.chart.rows.filter(r=>typeof r.label==='string'&&Number.isFinite(r.value)).slice(0,12);if(rows.length>=3){slide.addChart(pptx.ChartType[['pie','line','bar'].includes(s.chart.type)?s.chart.type:'bar'],[{name:'%',labels:rows.map(r=>r.label),values:rows.map(r=>r.value)}],{x:6.7,y:2.4,w:5.7,h:4,showLegend:s.chart.type==='pie',showValue:true,chartColors:[accent,'888888','AAAAAA','CCCCCC','555555']});}}
 slide.addText(String(i+1),{x:11.8,y:6.9,w:.7,h:.3,align:'right',fontSize:12,color:muted});
 }
 const buffer=await pptx.write({outputType:'nodebuffer'});res.type('application/vnd.openxmlformats-officedocument.presentationml.presentation');res.attachment('Slidivo.pptx');res.send(buffer);
 }catch(e){console.warn('Task failed:',e.message);res.status(500).json({error:'Task failed / Užduotis nepavyko'});}
});
app.use((err,req,res,next)=>{if(res.headersSent)return next(err);res.status(err.type==='entity.too.large'?413:400).json({error:'Invalid or oversized request'});});
const onListen = () => console.log('Slidivo AI: '+localScheme+'127.0.0.1:3000');
if(localHttps){
 const tlsDir=path.join(__dirname,'local-tls');
 require('node:https').createServer({key:fs.readFileSync(path.join(tlsDir,'key.pem')),cert:fs.readFileSync(path.join(tlsDir,'cert.pem')),minVersion:'TLSv1.2'},app).listen(3000,'127.0.0.1',onListen);
}else app.listen(3000,'127.0.0.1',onListen);
