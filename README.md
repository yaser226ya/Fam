<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>FAM Representative Pro</title><link rel="manifest" href="manifest.json"><meta name="theme-color" content="#0b5d66">
<style>
:root{--p:#0b5d66;--bg:#f2f6f6;--c:#fff;--t:#14292c;--l:#d5e2e3;--w:#b4470f}
@media(prefers-color-scheme:dark){:root{--bg:#0f1c1e;--c:#18292c;--t:#e6f0f0;--l:#2c4347;--w:#ff9b63;color-scheme:dark}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--t);font:16px/1.6 system-ui,"Noto Sans Arabic",Tahoma;padding-bottom:90px}
header{background:var(--p);color:#fff;padding:14px 16px;font-weight:700}main{max-width:760px;margin:auto;padding:12px}
nav{position:fixed;bottom:0;inset-inline:0;background:var(--c);border-top:1px solid var(--l);display:flex;overflow-x:auto;padding-bottom:env(safe-area-inset-bottom)}
nav button{flex:1 0 auto;border:0;background:none;color:inherit;padding:14px 12px;font:inherit}nav .on{color:var(--p);font-weight:700;box-shadow:inset 0 3px var(--p)}
@media(prefers-color-scheme:dark){nav .on{color:#6fd0da}}
.r{background:var(--c);border-bottom:1px solid var(--l);padding:10px 12px;white-space:pre-wrap}.g{display:grid;grid-template-columns:repeat(3,1fr);gap:8px}.g div{background:var(--c);border-radius:10px;padding:10px;text-align:center}.g b{display:block;font-size:26px}
button,.b{font:inherit;background:var(--p);color:#fff;border:0;border-radius:8px;padding:7px 14px;margin:3px;text-decoration:none;display:inline-block}
input,select,textarea{width:100%;font:inherit;padding:9px;border:1px solid var(--l);border-radius:8px;background:var(--c);color:inherit}h2{font-size:18px;margin:16px 0 6px}.w{color:var(--w)}
@media print{nav,button,.b,input,header{display:none}body{background:#fff;color:#000}.r{background:#fff}}
</style></head><body><header>FAM Representative Pro</header><main id="m"></main><nav id="n"></nav>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script><script>
const KEY='famrep1',$=s=>document.querySelector(s);
const S={ // [field,label,type]
contacts:{t:'الأطباء والصيادلة',f:[['name','الاسم'],['kind','النوع',['طبيب','صيدلي']],['spec','الاختصاص'],['sector','القطاع','@sectors'],['phone','الهاتف','tel'],['address','العنوان'],['notes','ملاحظات','area']]},
products:{t:'المنتجات',f:[['name','الاسم التجاري'],['sci','التركيب العلمي'],['uses','الاستطبابات','area'],['moa','آلية العمل','area'],['dose','الجرعات','area'],['adv','المميزات','area'],['safety','مضادات الاستطباب والتحذيرات والتداخلات','area'],['ref','المرجع (النشرة المعتمدة أو رابط الدراسة)','area'],['obj','اعتراضات وردودها (سطر لكل: الاعتراض | الرد)','area']]},
visits:{t:'الزيارات',f:[['date','تاريخ الزيارة','date'],['contact','الشخص','@contacts'],['product','المنتج','@products'],['result','النتيجة',['إيجابية','محايدة','سلبية','لم تتم']],['next','موعد المتابعة','date'],['notes','ملاحظات','area']]},
sectors:{t:'القطاعات',f:[['name','اسم القطاع'],['notes','ملاحظات','area']]}};
let db={contacts:[],products:[],visits:[],sectors:[],route:{}},page='home',q='',edit=null;
try{Object.assign(db,JSON.parse(localStorage.getItem(KEY)||'{}'))}catch(e){alert('تعذرت قراءة البيانات. لا تُدخل شيئاً قبل استعادة نسخة احتياطية.')}
const save=()=>{try{localStorage.setItem(KEY,JSON.stringify(db))}catch(e){alert('فشل الحفظ: صدّر نسخة احتياطية الآن')}};
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
const day=(d=new Date())=>new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10);
const live=k=>db[k].filter(x=>!x.del),get=(k,id)=>db[k].find(x=>x.id===id);
const val=(x,[f,,t])=>String(t&&t[0]==='@'?get(t.slice(1),x[f])?.name||'':x[f]||'');
const btn=(label,call)=>`<button onclick="${call}">${label}</button>`;
function row(k,x,extra=''){return `<div class="r">${S[k].f.filter(f=>x[f[0]]).map(f=>`<div><b>${f[1]}:</b> ${esc(val(x,f))}</div>`).join('')}${extra}${btn('تعديل',`form('${k}','${x.id}')`)}${btn('حذف',`del('${k}','${x.id}')`)}${k==='contacts'&&x.phone?`<a class="b" href="tel:${esc(x.phone)}">اتصال</a>`:''}</div>`}
function list(k){const items=live(k).filter(x=>S[k].f.map(f=>val(x,f)).join(' ').toLowerCase().includes(q.toLowerCase()));if(k==='visits')items.sort((a,b)=>(b.date||'').localeCompare(a.date||''));
return items.map(x=>row(k,x)).join('')||'<p>لا توجد سجلات. اضغط «إضافة».</p>'}
function form(k,id){edit={k,id};const x=get(k,id)||{date:day()};
$('#m').innerHTML=`<h2>${id?'تعديل':'إضافة'}: ${S[k].t}</h2>`+S[k].f.map(([f,l,t])=>{const v=esc(x[f]);let i;
if(Array.isArray(t)||t?.[0]==='@'){const o=Array.isArray(t)?t.map(a=>[a,a]):[['','—'],...live(t.slice(1)).map(a=>[a.id,a.name])];i=`<select id="f_${f}">${o.map(([a,b])=>`<option value="${esc(a)}" ${a===x[f]?'selected':''}>${esc(b)}</option>`).join('')}</select>`}
else i=t==='area'?`<textarea id="f_${f}" rows="3">${v}</textarea>`:`<input id="f_${f}" type="${t||'text'}" value="${v}">`;return `<label>${l}${i}</label>`}).join('')+btn('حفظ','submit()')+btn('إلغاء','render()');scrollTo(0,0)}
function submit(){const{k,id}=edit,o=id?get(k,id):{id:Date.now().toString(36)+Math.random().toString(36).slice(2,6)};const v={};S[k].f.forEach(([f])=>v[f]=$('#f_'+f).value.trim());
const first=S[k].f[k==='visits'?1:0];if(!v[first[0]])return alert('الحقل مطلوب: '+first[1]);Object.assign(o,v);if(!id)db[k].push(o);save();render()}
function del(k,id){if(confirm('نقل إلى سلة المحذوفات؟')){get(k,id).del=1;save();render()}}
function restore(k,id){delete get(k,id).del;save();render()}
const pending=()=>live('visits').filter(v=>v.next&&!live('visits').some(w=>w!==v&&w.contact===v.contact&&w.date>=v.next)).sort((a,b)=>a.next.localeCompare(b.next));
function stats(){const d=new Date(),w=new Date(d);w.setDate(d.getDate()-(d.getDay()+1)%7);const t=day(),n=from=>live('visits').filter(v=>v.date>=from&&v.date<=t).length;return{today:n(t),week:n(day(w)),month:n(t.slice(0,8)+'01')}}
function follow(v){return `<div class="r ${v.next<day()?'w':''}">${v.next<day()?'متأخرة: ':''}${v.next} ${esc(get('contacts',v.contact)?.name)} ${btn('أضف لتقويم الهاتف',`ics('${v.id}')`)}</div>`}
const V={
home(){const s=stats(),c=live('contacts');return `<div class="g">${[['زيارات اليوم',s.today],['هذا الأسبوع',s.week],['هذا الشهر',s.month],['الأطباء',c.filter(x=>x.kind==='طبيب').length],['الصيدليات',c.filter(x=>x.kind==='صيدلي').length],['المنتجات',live('products').length]].map(([l,n])=>`<div><b>${n}</b>${l}</div>`).join('')}</div><h2>المتابعات</h2>${pending().map(follow).join('')||'<p>لا توجد متابعات معلقة.</p>'}`},
route(){const sec=db.route.sector||'',ids=db.route[sec]||[],all=live('contacts').filter(c=>c.sector===sec),pos=c=>ids.indexOf(c.id)+1||1e9;all.sort((a,b)=>pos(a)-pos(b));
return `<h2>خط السير</h2><select onchange="db.route.sector=this.value;save();render()"><option value="">اختر القطاع</option>${live('sectors').map(s=>`<option value="${s.id}" ${s.id===sec?'selected':''}>${esc(s.name)}</option>`).join('')}</select>${sec?all.map((c,i)=>`<div class="r">${i+1}. ${esc(c.name)} (${esc(c.kind)}) ${esc(c.address)} ${btn('↑',`move('${c.id}',-1)`)}${btn('↓',`move('${c.id}',1)`)}<a class="b" target="_blank" href="https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(c.address||c.name)}">الخريطة</a></div>`).join(''):''}<h2>القطاعات</h2>${btn('إضافة قطاع',"form('sectors')")}${list('sectors')}`},
assist(){const c=get('contacts',db.route.c),p=get('products',db.route.p),sel=(k,key,l)=>`<select onchange="db.route.${key}=this.value;render()"><option value="">${l}</option>${live(k).map(x=>`<option value="${x.id}" ${x.id===db.route[key]?'selected':''}>${esc(x.name)}</option>`).join('')}</select>`;
let out='<p>اختر الشخص والمنتج لتجهيز الزيارة. يعتمد السيناريو على بياناتك المسجلة فقط.</p>';
if(c&&p){const m=x=>esc(x||'غير مسجل، أكمله من النشرة المعتمدة'),focus=c.kind==='صيدلي'?'التوفر، طريقة الاستعمال، التداخلات ونصائح صرف الدواء':`حالات مرضى اختصاص ${c.spec||'الطبيب'} التي تدخل ضمن الاستطبابات المعتمدة`;
out=`<h2>سيناريو الزيارة</h2><div class="r">1. الافتتاح: «${c.kind==='صيدلي'?'أستاذ/ة':'دكتور/ة'} ${esc(c.name)}، أشكرك على وقتك. هل تسمح بدقيقتين عن ${esc(p.name)}؟»
2. سؤال استكشافي: «ما أكثر ما يهمك عند اختيار علاج لهذه الحالات؟»
3. محور العرض: ${esc(focus)}
4. الاستطبابات: ${m(p.uses)}
5. الميزة: ${m(p.adv)}
6. السلامة: ${m(p.safety)}
7. الختام: «هل لديك حالات مناسبة؟ متى يناسبك أن أعود لمتابعة رأيك؟»</div><h2>تدرّب على الاعتراضات</h2>`+[...(p.obj||'').split('\n').filter(Boolean).map(l=>l.split('|')),['لدي بديل أستخدمه وأنا مرتاح له','اسأل عما يرضيه وما ينقصه، ثم اذكر فرقاً موثقاً فقط'],['ما الدليل على ذلك؟','قدّم المرجع المسجل، وإن لم تعرف فعِد بالعودة بالإجابة'],['ماذا عن الآثار الجانبية؟','اذكرها كما في النشرة دون تقليل، وأبلغ الشركة عن أي أثر يُذكر لك']].map(([a,b])=>`<details class="r"><summary>${esc(a)}</summary>${m(b)}</details>`).join('')}
return sel('contacts','c','اختر الشخص')+sel('products','p','اختر المنتج')+out},
products(){return page_('products')+'<h2>التحقق العلمي</h2>'+live('products').filter(p=>p.sci).map(p=>{const s=encodeURIComponent(p.sci);return `<div class="r">${esc(p.name)}<br><a class="b" target="_blank" href="https://pubmed.ncbi.nlm.nih.gov/?term=${s}">PubMed</a><a class="b" target="_blank" href="https://dailymed.nlm.nih.gov/dailymed/search.cfm?query=${s}">DailyMed</a><a class="b" target="_blank" href="https://www.medicines.org.uk/emc/search?q=${s}">EMC</a></div>`}).join('')},
data(){return `<h2>التصدير والنسخ</h2>${btn('تصدير Excel','xlsx()')}${btn('طباعة / PDF','report()')}${btn('نسخة احتياطية','backup()')}<label>استعادة نسخة احتياطية<input type="file" accept=".json" onchange="load(this.files[0])"></label><h2>سلة المحذوفات</h2>${Object.keys(S).flatMap(k=>db[k].filter(x=>x.del).map(x=>`<div class="r">${S[k].t}: ${esc(x.name||x.date)} ${btn('استعادة',`restore('${k}','${x.id}')`)}</div>`)).join('')||'<p>السلة فارغة.</p>'}`}};
function page_(k){return `<h2>${S[k].t}</h2>${btn('إضافة',`form('${k}')`)}<input placeholder="بحث" value="${esc(q)}" oninput="q=this.value;document.querySelector('#l').innerHTML=list('${k}')"><div id="l">${list(k)}</div>`}
const tabs=[['home','الرئيسية'],['contacts','العملاء'],['visits','الزيارات'],['products','المنتجات'],['route','المناطق'],['assist','المساعد'],['data','البيانات']];
function render(){$('#m').innerHTML=V[page]?V[page]():page_(page);$('#n').innerHTML=tabs.map(([k,l])=>`<button class="${k===page?'on':''}" onclick="page='${k}';q='';render()">${l}</button>`).join('')}
function move(id,d){const a=db.route.sector,ids=live('contacts').filter(c=>c.sector===a).map(c=>c.id),o=db.route[a]||[];ids.sort((x,y)=>(o.indexOf(x)+1||1e9)-(o.indexOf(y)+1||1e9));const i=ids.indexOf(id),j=i+d;if(j<0||j>=ids.length)return;[ids[i],ids[j]]=[ids[j],ids[i]];db.route[a]=ids;save();render()}
function dl(name,text,type){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([text],{type}));a.download=name;a.click()}
const backup=()=>dl(`fam-backup-${day()}.json`,JSON.stringify(db),'application/json');
async function load(f){try{const d=JSON.parse(await f.text());if(!Object.keys(S).every(k=>Array.isArray(d[k])))throw 0;if(!confirm('ستُستبدل البيانات الحالية. متابعة؟'))return;db={route:{},...d};save();render();alert('تمت الاستعادة')}catch(e){alert('ملف غير صالح')}}
const table=k=>live(k).map(x=>Object.fromEntries(S[k].f.map(f=>[f[1],val(x,f)])));
function xlsx(){if(!window.XLSX)return alert('اتصل بالإنترنت مرة واحدة ثم أعد فتح التطبيق');const wb=XLSX.utils.book_new();wb.Workbook={Views:[{RTL:true}]};Object.keys(S).forEach(k=>XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(table(k)),S[k].t));XLSX.writeFile(wb,`fam-${day()}.xlsx`)}
function report(){$('#m').innerHTML=btn('رجوع','render()')+Object.keys(S).map(k=>`<h2>${S[k].t}</h2>`+table(k).map(r=>`<div class="r">${Object.entries(r).filter(e=>e[1]).map(([a,b])=>esc(a+': '+b)).join('\n')}</div>`).join('')).join('');print()}
function ics(id){const v=get('visits',id),d=v.next.replace(/-/g,'');dl('followup.ics',['BEGIN:VCALENDAR','VERSION:2.0','PRODID:-//FAM//Rep//AR','BEGIN:VEVENT',`UID:${id}@fam`,`DTSTAMP:${d}T000000Z`,`DTSTART:${d}T090000`,'DURATION:PT30M',`SUMMARY:متابعة ${get('contacts',v.contact)?.name||''}`,'BEGIN:VALARM','ACTION:DISPLAY','DESCRIPTION:متابعة','TRIGGER:-PT1H','END:VALARM','END:VEVENT','END:VCALENDAR'].join('\r\n'),'text/calendar')}
render();navigator.storage?.persist?.();
if('serviceWorker'in navigator)navigator.serviceWorker.register('sw.js');
</script></body></html>
