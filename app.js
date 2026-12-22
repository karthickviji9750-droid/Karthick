var CO={A:0,B:1,C:2,'N/A':3},CL={},CLN='',CK='smt_ppm_class_v1',R=[],FILES={},CH={},SEL=null,ROLE=null,ST={tp:{k:'ppm',d:-1},tm:{k:'ppm',d:-1},td:{k:'ppm',d:-1},tdy:{k:'k',d:1},tc:{k:'ord',d:1},tpd:{k:'k',d:1},tmo:{k:'ppm',d:-1},tsl:{k:'ppm',d:-1}};
var $=function(i){return document.getElementById(i)};
function ch(p,q){for(var c=p.firstElementChild;c;c=c.nextElementSibling)if(c.tagName===q)return c.textContent.trim();return''}
function pd(s){var m=(s||'').match(/(\d+)\D+(\d+)\D+(\d+)\D+(\d+):(\d+):?(\d*)/);return m?new Date(+m[1],m[2]-1,+m[3],+m[4],+m[5],+(m[6]||0)):null}
function p2(n){return('0'+n).slice(-2)}
function fd(d){return d?d.getFullYear()+'-'+p2(d.getMonth()+1)+'-'+p2(d.getDate())+' '+p2(d.getHours())+':'+p2(d.getMinutes()):''}
function esc(s){return String(s).replace(/[&<>"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
function fmt(n){return Math.round(n).toLocaleString('en-IN')}
function pp(n,p){return p?n/p*1e6:0}
function fnDate(n){var m,y,mo,d;if(m=n.match(/(\d{4})[-_. ](\d{1,2})[-_. ](\d{1,2})/)){y=+m[1];mo=+m[2];d=+m[3]}else if(m=n.match(/(\d{1,2})[-_. ](\d{1,2})[-_. ](\d{4})/)){d=+m[1];mo=+m[2];y=+m[3]}else if(m=n.match(/(\d{2})(\d{2})(\d{4})/)){d=+m[1];mo=+m[2];y=+m[3]}else return null;
var t=new Date(y,mo-1,d);return t.getFullYear()===y&&t.getMonth()===mo-1&&t.getDate()===d?t:null}
function cls(p){return CL[String(p).trim().toUpperCase()]||'N/A'}
function cc(c){return c==='A'?'cA':c==='B'?'cB':c==='C'?'cC':'cN'}
function parse(txt,name,path){
var x=new DOMParser().parseFromString(txt,'text/xml');
if(x.getElementsByTagName('parsererror').length)return 0;
var s=x.getElementsByTagName('Search')[0]||x.documentElement,line=ch(s,'LineName')||name,f0=pd(ch(s,'FromDate')),t0=pd(ch(s,'ToDate')),out=[],fdt=null;(path||name).split('/').reverse().some(function(sg){fdt=fnDate(sg);return!!fdt});
function sh(x){if(!x||!fdt)return x;var s=new Date(f0||x);s.setHours(0,0,0,0);return new Date(x.getTime()+fdt.getTime()-s.getTime())}
[].forEach.call(x.getElementsByTagName('Machine'),function(m){var mf=ch(m,'Name'),mn=mf.split(/[\s(-]/)[0];
[].forEach.call(m.getElementsByTagName('Recipe'),function(rc){var md=ch(rc,'Name'),f=sh(pd(ch(rc,'StartTime'))||f0),t=sh(pd(ch(rc,'EndTime'))||t0);
[].forEach.call(rc.getElementsByTagName('Item'),function(it){var g=function(q){return+ch(it,q)||0},p=ch(it,'PartName');
if(!p&&!g('PickupCount'))return;
out.push({day:f?fd(f).slice(0,10):'Unknown',file:name,line:line,mc:mn,mcf:mf,md:md,part:p||'(blank)',stage:ch(it,'Stage'),pos:ch(it,'Pos'),f:f,t:t,pick:g('PickupCount'),rej:g('RejectParts'),miss:g('PickupMiss'),err:g('ErrorParts'),dis:g('DislodgedParts')})})})});
if(!out.length)return 0;FILES[name]=out;return out.length}
function load(items){
var xs=items.filter(function(i){return/\.xml$/i.test(i.f.name)});
if(!xs.length){alert('No XML files found in the selection.');return}
Promise.all(xs.map(function(i){var ps=i.p.split('/'),nm=ps.pop(),dir=ps.pop()||'',key=dir?dir+'/'+nm:nm;
return i.f.text().then(function(t){return[key,parse(t,key,i.p)]})})).then(function(a){
var b=a.filter(function(x){return!x[1]}).map(function(x){return x[0]});if(b.length)alert('Could not read these file(s) (not a PartUsage XML, or empty): '+b.join(', '));sync()})}
function walk(en,path,out){return new Promise(function(res){
if(en.isFile){en.file(function(f){out.push({f:f,p:path+f.name});res()},function(){res()})}
else if(en.isDirectory){var rd=en.createReader(),all=[];(function nx(){rd.readEntries(function(a){if(a.length){all=all.concat([].slice.call(a));nx()}else{Promise.all(all.map(function(x){return walk(x,path+en.name+'/',out)})).then(res)}},function(){res()})})()}
else res()})}
function dropItems(dt){var out=[],es=[].slice.call(dt.items||[]).map(function(i){return i.webkitGetAsEntry&&i.webkitGetAsEntry()}).filter(Boolean);
if(!es.length)return Promise.resolve([].map.call(dt.files,function(f){return{f:f,p:f.name}}));
return Promise.all(es.map(function(e){return walk(e,'',out)})).then(function(){return out})}
function buildClass(wb){var ws=wb.Sheets[wb.SheetNames[0]],m={},n=0;if(!ws||!ws['!ref'])return{m:m,n:0};
var rg=XLSX.utils.decode_range(ws['!ref']);rg.s.c=0;rg.s.r=0;ws['!ref']=XLSX.utils.encode_range(rg);
XLSX.utils.sheet_to_json(ws,{header:1,raw:false,defval:''}).forEach(function(r){var p=String(r[2]||'').trim().toUpperCase(),c=String(r[3]||'').trim().toUpperCase();if(p&&(c==='A'||c==='B'||c==='C')){m[p]=c;n++}});
return{m:m,n:n}}
function loadClass(f){if(ROLE!=='admin')return;if(!window.XLSX){alert('Excel library not loaded.');return}
f.arrayBuffer().then(function(b){var r;try{r=buildClass(XLSX.read(b,{type:'array'}))}catch(e){r={n:0}}
if(!r.n){alert('No class data found. Expected: column C = Material (part number) and column D = ABC Indicator (A / B / C).');return}
CL=r.m;CLN=f.name;try{localStorage.setItem(CK,JSON.stringify({n:CLN,m:CL}))}catch(e){alert('Class list loaded, but it could not be saved on this computer (storage full or blocked).')}sync()})}
function pack(){var S=[],ix=Object.create(null),g=function(s){s=String(s);if(!(s in ix)){ix[s]=S.length;S.push(s)}return ix[s]},o={};
Object.keys(FILES).forEach(function(k){o[k]=FILES[k].map(function(r){return[g(r.day),g(r.file),g(r.line),g(r.mc),g(r.md),g(r.part),g(r.stage),g(r.pos),r.f?+r.f:0,r.t?+r.t:0,r.pick,r.rej,r.miss,r.err,r.dis,g(r.mcf)]})});return JSON.stringify({v:3,S:S,o:o})}
function unpack(s){var d=JSON.parse(s),o={};if(d.v!==3)return o;var S=d.S;
Object.keys(d.o).forEach(function(k){o[k]=d.o[k].map(function(a){return{day:S[a[0]],file:S[a[1]],line:S[a[2]],mc:S[a[3]],md:S[a[4]],part:S[a[5]],stage:S[a[6]],pos:S[a[7]],f:a[8]?new Date(a[8]):null,t:a[9]?new Date(a[9]):null,pick:a[10],rej:a[11],miss:a[12],err:a[13],dis:a[14],mcf:S[a[15]]}})});return o}
function opts(id,k,all){var el=$(id),cur=el.value,s={};R.forEach(function(r){s[r[k]]=1});var v=Object.keys(s).sort();
el.innerHTML='<option value="">'+all+'</option>'+v.map(function(x){return'<option>'+esc(x)+'</option>'}).join('');if(v.indexOf(cur)>=0)el.value=cur}
var SK='smt_ppm_files_v3';
function sync(){R=[];Object.keys(FILES).forEach(function(k){R=R.concat(FILES[k])});
var nf=Object.keys(FILES).length;$('fw').style.display=nf?'':'none';$('fs').textContent='Loaded files ('+nf+') – click to show / hide';
$('fl').innerHTML=Object.keys(FILES).map(function(k){return'<span class="chip">'+esc(k)+' → '+FILES[k][0].day+' ('+FILES[k].length+' rows)<b data-f="'+esc(k)+'">×</b></span>'}).join('');
var fr=R.map(function(r){return r.f}).filter(Boolean).sort(function(a,b){return a-b}),to=R.map(function(r){return r.t}).filter(Boolean).sort(function(a,b){return b-a});
var sv=' | Saved on this computer';try{localStorage.setItem(SK,pack())}catch(e){sv=' | Auto-save not available (storage full or blocked)'}
$('info').textContent=R.length?Object.keys(FILES).length+' file(s), '+R.length+' rows | Data range: '+fd(fr[0])+' → '+fd(to[0])+sv:'';
if(ROLE==='admin'&&!DS&&R.length){var dl0=dayList();if(dl0.length){$('gm').value='d';$('pdy').value=dl0[dl0.length-1]}DS=1}
if(ROLE==='admin'&&!AC&&R.length&&Object.keys(CL).length){$('upd').open=false;AC=1}
var ps0={};R.forEach(function(r){ps0[r.part]=1});var pn0=Object.keys(ps0),mt0=pn0.filter(function(p){return cls(p)!=='N/A'}).length,cn0=Object.keys(CL).length;
$('cinfo').textContent=cn0?'Class file: '+CLN+' – '+cn0+' parts. Matched in droppage data: '+mt0+' of '+pn0.length+' parts; the rest show N/A.':'No class file loaded – all parts show N/A.';
render()}
function mon(d){var t=new Date(d+'T00:00:00');t.setDate(t.getDate()-(t.getDay()+6)%7);return t}
function GM(){return{a:'d',d:'r',w:'d',m:'d',h:'h'}[$('gm').value]}
function inPer(r){var m=$('gm').value,d=$('pdy').value;
if(m==='d')return!d||r.day===d;
if(m==='h')return(!d||r.day===d)&&($('phr').value===''||(r.f&&r.f.getHours()===+$('phr').value));
if(m==='m'){var v=$('pmo').value;return!v||r.day.slice(0,7)===v}
if(m==='w'){if(!d)return true;var a=mon(d),b=new Date(a);b.setDate(a.getDate()+7);var x=new Date(r.day+'T00:00:00');return x>=a&&x<b}
return true}
function pk(){var m=$('gm').value;$('bd').style.display=(m==='d'||m==='w'||m==='h')?'':'none';$('bm').style.display=m==='m'?'':'none';$('bh').style.display=m==='h'?'':'none';
$('bdl').textContent=m==='w'?'Pick any date in the week':'Select date';
var ds=R.map(function(r){return r.day}).filter(function(x){return x!=='Unknown'}).sort(),last=ds[ds.length-1];
if(last){if(!$('pdy').value)$('pdy').value=last;if(!$('pmo').value)$('pmo').value=last.slice(0,7)}
var w='';if(m==='w'&&$('pdy').value){var a=mon($('pdy').value),b=new Date(a);b.setDate(a.getDate()+6);w='Selected week: '+fd(a).slice(0,10)+' (Monday) to '+fd(b).slice(0,10)+' (Sunday)'}
$('wk').textContent=w}
function flt(sk){var lv=sk?{sl:0,sm:1,sc:2,scl:3}[sk]:9,l=$('sl').value,m=$('sm').value,c=$('sc').value,k=$('scl').value,q=$('sp').value.trim().toLowerCase(),a=$('d1').value?new Date($('d1').value):null,b=$('d2').value?new Date($('d2').value):null;
return R.filter(function(r){return(lv<1||!l||r.line===l)&&(lv<2||!m||r.md===m)&&(lv<3||!c||r.mc===c)&&(lv<4||!k||cls(r.part)===k)&&(!q||r.part.toLowerCase().indexOf(q)>=0)&&(!a||(r.f&&r.f>=a))&&(!b||(r.f&&r.f<=b))&&inPer(r)})}
var FS=[['sl',function(r){return r.line},'All lines'],['sm',function(r){return r.md},'All models'],['sc',function(r){return r.mc},'All machines'],['scl',function(r){return cls(r.part)},'All classes']];
function syncOpts(){for(var it=0;it<4;it++){var ch=false;FS.forEach(function(f){var el=$(f[0]),cur=el.value,s={};flt(f[0]).forEach(function(r){s[f[1](r)]=1});
var v=Object.keys(s).sort(f[0]==='scl'?function(a,b){return CO[a]-CO[b]}:lnat),key=v.join('\u0001');
if(el.getAttribute('data-ok')!==key){el.innerHTML='<option value="">'+f[2]+'</option>'+v.map(function(x){return'<option>'+esc(x)+'</option>'}).join('');el.setAttribute('data-ok',key);el.value=cur}
if(cur&&v.indexOf(cur)<0){el.value='';ch=true}});if(!ch)break}}
function loss(o){return($('cm').checked?o.miss:0)+($('ce').checked?o.err:0)+($('cr').checked?o.rej:0)+($('cd').checked?o.dis:0)}
function agg(rows,kf){var M={};rows.forEach(function(r){var k=kf(r),o=M[k];if(!o)o=M[k]={k:k,part:r.part,mc:r.mc,md:r.md,pick:0,miss:0,err:0,rej:0,dis:0,loc:{},mcs:{},pts:{},cls:cls(r.part)};
o.pick+=r.pick;o.miss+=r.miss;o.err+=r.err;o.rej+=r.rej;o.dis+=r.dis;o.loc[r.stage+'-'+r.pos]=1;o.mcs[r.mc]=1;o.pts[r.part]=1});
return Object.keys(M).map(function(k){var o=M[k];o.loss=loss(o);o.ppm=pp(o.loss,o.pick);o.loc=Object.keys(o.loc).join(', ');o.mcs=Object.keys(o.mcs).sort().join(', ');o.np=Object.keys(o.pts).length;o.ord=CO[o.k]===undefined?9:CO[o.k];return o})}
function tbl(id,cols,rows,tg,clk){var st=ST[id],el=$(id);
rows=rows.slice().sort(function(a,b){var x=a[st.k],y=b[st.k];return(x>y?1:x<y?-1:0)*st.d});
var h='<tr>'+cols.map(function(c){return c[0]==='act'?'<th style="cursor:default">'+c[1]+'</th>':'<th data-k="'+c[0]+'">'+c[1]+(st.k===c[0]?(st.d<0?' ▼':' ▲'):'')+'</th>'}).join('')+'</tr>';
rows.forEach(function(r){h+='<tr'+(clk?' class="cl'+(SEL===r.part?' sel':'')+'" data-p="'+esc(r.part)+'"':'')+'>'+cols.map(function(c){var v=r[c[0]];if(c[0]==='act'){var ak=AKF[id](r);return'<td><input class="ai" data-ak="'+esc(ak)+'" value="'+esc(ACT[ak]||'')+'" placeholder="Type action taken"></td>'}if(c[0]==='ppm')return'<td class="'+(v>tg?'bad':'good')+'">'+fmt(v)+'</td>';return'<td>'+(typeof v==='number'?fmt(v):esc(v))+'</td>'}).join('')+'</tr>'});
el.innerHTML=rows.length?h:'<tr><td>No data – attach XML files.</td></tr>';
el.onclick=function(e){if(e.target.tagName==='INPUT')return;var k=e.target.getAttribute('data-k');if(k){st.d=st.k===k?-st.d:-1;st.k=k;render();return}var tr=e.target.closest('tr[data-p]');if(tr)pick(tr.getAttribute('data-p'))}}
function clsTbl(L0,tg){var h='<tr><th>Part</th><th>Machine</th><th>Stage-Pos</th><th>Pickup</th><th>Pickup miss</th><th>Error</th><th>Reject</th><th>Dislodged</th><th>Loss</th><th>PPM</th><th>Action taken</th></tr>',any=false;
['A','B','C','N/A'].forEach(function(c){var L=L0.filter(function(o){return o.cls===c}).sort(function(a,b){return b.loss-a.loss||b.ppm-a.ppm});if(!L.length)return;any=true;
var pk=0,ls=0;L.forEach(function(o){pk+=o.pick;ls+=o.loss});
h+='<tr class="gh"><td colspan="11">Class '+c+(c==='N/A'?' (not in class file)':'')+' – '+L.length+' parts | Pickup '+fmt(pk)+' | Loss '+fmt(ls)+' | PPM '+fmt(pp(ls,pk))+'</td></tr>';
L.forEach(function(o){h+='<tr class="cl'+(SEL===o.part?' sel':'')+'" data-p="'+esc(o.part)+'"><td>'+esc(o.part)+'</td><td>'+esc(o.mcs)+'</td><td>'+esc(o.loc)+'</td><td>'+fmt(o.pick)+'</td><td>'+fmt(o.miss)+'</td><td>'+fmt(o.err)+'</td><td>'+fmt(o.rej)+'</td><td>'+fmt(o.dis)+'</td><td>'+fmt(o.loss)+'</td><td class="'+(o.ppm>tg?'bad':'good')+'">'+fmt(o.ppm)+'</td><td><input class="ai" data-ak="P|'+esc(o.part)+'" value="'+esc(ACT['P|'+o.part]||'')+'" placeholder="Type action taken"></td></tr>'})});
$('tcl').innerHTML=any?h:'<tr><td>No data – attach XML files.</td></tr>'}
function pickEv(e){if(e.target.tagName==='INPUT')return;var r=e.target.closest('[data-p]');if(r)pick(r.getAttribute('data-p'))}
function pick(p){SEL=p;render();$('dt').scrollIntoView({behavior:'smooth',block:'start'})}
function mk(id,cfg){if(CH[id])CH[id].destroy();if(window.Chart)CH[id]=new Chart($(id),cfg)}
var TY=[['cm','Pickup miss','miss','#e5484d'],['ce','Error','err','#f5a524'],['cr','Reject','rej','#8e4ec6'],['cd','Dislodged','dis','#2f7bf6']];
function gk(r,g){var d=r.day;if(g==='d'||d==='Unknown')return d;if(g==='h')return r.f?d+' '+p2(r.f.getHours())+':00':d;if(g==='m')return d.slice(0,7);if(g==='w'){var t=new Date(d+'T00:00:00'),w=(t.getDay()+6)%7;t.setDate(t.getDate()-w);return'Week of '+fd(t).slice(0,10)}return fd(r.f)}
function byk(a,b){return a.k<b.k?-1:a.k>b.k?1:0}
function render(){
if(ROLE!=='admin')return;
pk();syncOpts();
var F=flt(),tg=+$('tg').value||0,mp=+$('mn').value||0,g=GM(),pm=$('gp').value==='s';
buildTabs();showView();dateBar();ctxSet(F,tg);if(TAB!=='dash'){renderTab(F,tg);return}
var T=agg(F,function(){return'a'})[0]||{pick:0,miss:0,err:0,rej:0,dis:0,loss:0,ppm:0};
function K(l,v,c){return'<div class="k"><span>'+l+'</span><b'+(c?' class="'+c+'"':'')+'>'+v+'</b></div>'}
$('kp').innerHTML=K('Total pickups',fmt(T.pick))+K('Total loss qty',fmt(T.loss))+K('Drop PPM',fmt(T.ppm),T.ppm>tg?'bad':'good')+K('Target PPM',fmt(tg))+
K('Pickup miss PPM',fmt(pp(T.miss,T.pick)))+K('Error PPM',fmt(pp(T.err,T.pick)))+K('Reject PPM',fmt(pp(T.rej,T.pick)))+K('Dislodged PPM',fmt(pp(T.dis,T.pick)));
var tx=getComputedStyle(document.body).color,gr='rgba(128,128,128,.25)',ck=TY.filter(function(t){return $(t[0]).checked});
function ax(st){return{x:{stacked:st,beginAtZero:true,ticks:{color:tx},grid:{color:gr}},y:{stacked:st,beginAtZero:true,ticks:{color:tx},grid:{color:gr}}}}
function combo(id,A){mk(id,{type:'bar',data:{labels:A.map(function(o){return o.k}),datasets:[
{type:'bar',label:'Loss qty',maxBarThickness:70,data:A.map(function(o){return o.loss}),backgroundColor:'rgba(245,165,36,.75)',yAxisID:'y'},
{type:'line',label:'PPM',data:A.map(function(o){return Math.round(o.ppm)}),borderColor:'#2f7bf6',backgroundColor:'#2f7bf6',tension:.2,pointRadius:4,yAxisID:'y1'},
{type:'line',label:'Target PPM',data:A.map(function(){return tg}),borderColor:'#e5484d',borderDash:[6,5],pointRadius:0,yAxisID:'y1'}]},
options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{labels:{color:tx}}},scales:{x:{ticks:{color:tx},grid:{color:gr}},
y:{beginAtZero:true,position:'left',title:{display:true,text:'Loss qty',color:tx},ticks:{color:tx},grid:{color:gr}},
y1:{beginAtZero:true,position:'right',title:{display:true,text:'PPM',color:tx},ticks:{color:tx},grid:{drawOnChartArea:false}}}}})}
combo('c1',agg(F,function(r){return gk(r,g)}).sort(byk));
var PA0=agg(F,function(r){return r.part}).filter(function(o){return o.pick>=mp&&o.loss>0}).sort(function(a,b){return b.loss-a.loss});
var tot=PA0.reduce(function(s,o){return s+o.loss},0),PP=PA0.slice(0,10),cum=0;
var cp=PP.map(function(o){cum+=o.loss;return tot?Math.round(cum/tot*1000)/10:0});
mk('c3',{type:'bar',data:{labels:PP.map(function(o){return o.k}),datasets:ck.map(function(t){return{type:'bar',label:t[1],data:PP.map(function(o){return o[t[2]]}),backgroundColor:t[3],yAxisID:'y'}}).concat([{type:'line',label:'Cumulative %',data:cp,borderColor:'#12805c',backgroundColor:'#12805c',pointRadius:4,yAxisID:'y1'}])},
options:{responsive:true,maintainAspectRatio:false,onClick:function(e,a){if(a.length){var p=PP[a[0].index].k;setTimeout(function(){pick(p)},0)}},plugins:{legend:{labels:{color:tx}}},
scales:{x:{stacked:true,ticks:{color:tx,maxRotation:60},grid:{color:gr}},y:{stacked:true,beginAtZero:true,title:{display:true,text:'Loss qty',color:tx},ticks:{color:tx},grid:{color:gr}},
y1:{position:'right',min:0,max:100,title:{display:true,text:'Cumulative %',color:tx},ticks:{color:tx},grid:{drawOnChartArea:false}}}}});
var MA=agg(F,function(r){return r.mc}).sort(byk);
mk('c2',{type:'bar',data:{labels:MA.map(function(o){return o.k}),datasets:ck.map(function(t){return{label:t[1],data:MA.map(function(o){return Math.round(pp(o[t[2]],o.pick))}),backgroundColor:t[3]}})},
options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{labels:{color:tx}}},scales:ax(true)}});
var tl=ck.reduce(function(s,t){return s+T[t[2]]},0);
mk('c5',{type:'doughnut',data:{labels:ck.map(function(t){return t[1]+' – '+fmt(T[t[2]])+' ('+(tl?Math.round(T[t[2]]/tl*100):0)+'%)'}),datasets:[{data:ck.map(function(t){return T[t[2]]}),backgroundColor:ck.map(function(t){return t[3]})}]},
options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom',labels:{color:tx}}}}});
var MD=agg(F,function(r){return r.md}).sort(function(a,b){return b.ppm-a.ppm});
mk('c6',{type:'bar',data:{labels:MD.map(function(o){return o.k}),datasets:[{label:'PPM',data:MD.map(function(o){return Math.round(o.ppm)}),backgroundColor:MD.map(function(o){return o.ppm>tg?'#e5484d':'#3fb68b'})}]},
options:{indexAxis:'y',responsive:true,maintainAspectRatio:false,plugins:{legend:{display:false}},scales:{x:{beginAtZero:true,ticks:{color:tx},grid:{color:gr}},y:{ticks:{color:tx,callback:function(v){var s=String(this.getLabelForValue(v));return s.length>20?s.slice(0,19)+'…':s}},grid:{display:false}}}}});
var N=[['pick','Pickup'],['miss','Pickup miss'],['err','Error'],['rej','Reject'],['dis','Dislodged'],['loss','Loss'],['ppm','PPM']];
var PA=agg(F,function(r){return pm?r.mc+'|'+r.stage+'|'+r.pos+'|'+r.part:r.part}).filter(function(o){return o.pick>=mp});
tbl('tp',[['part','Part'],['cls','Class'],['mcs','Machine'],['loc','Stage-Pos']].concat(N,[['act','Action taken']]),PA,tg,1);
tbl('tm',[['k','Machine']].concat(N),agg(F,function(r){return r.mc}),tg);
tbl('td',[['k','Model']].concat(N),agg(F,function(r){return r.md}),tg);
var CA=agg(F,function(r){return cls(r.part)});
tbl('tc',[['k','Class'],['np','Parts']].concat(N),CA,tg);
CA.sort(function(a,b){return a.ord-b.ord});
mk('c7',{type:'bar',data:{labels:CA.map(function(o){return o.k}),datasets:ck.map(function(t){return{label:t[1],data:CA.map(function(o){return Math.round(pp(o[t[2]],o.pick))}),backgroundColor:t[3]}})},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{labels:{color:tx}}},scales:ax(true)}});
var PL2=agg(F,function(r){return r.part}).filter(function(o){return o.pick>=mp});
clsTbl(PL2,tg);
var TL=PL2.filter(function(o){return o.loss>0}).sort(function(a,b){return b.loss-a.loss||b.ppm-a.ppm}).slice(0,100);
$('tl').innerHTML=$('tl2').innerHTML=TL.length?TL.map(function(o,i){return'<div class="ti" data-p="'+esc(o.part)+'"><span class="rk">'+(i+1)+'</span><span class="pn" title="'+esc(o.part)+'">'+esc(o.part)+'</span><span class="bx '+cc(o.cls)+'">'+o.cls+'</span><span>'+fmt(o.loss)+'</span><span class="'+(o.ppm>tg?'bad':'good')+'">'+fmt(o.ppm)+'</span></div>'}).join(''):'<div class="sub">No drops found.</div>';

var PL={d:'Day',h:'Hour',r:'Report window'}[g];$('hpd').textContent=PL+' wise data';
tbl('tpd',[['k',PL]].concat(N),agg(F,function(r){return gk(r,g)}),tg);
var dt=$('dt'),P=SEL?F.filter(function(r){return r.part===SEL}):[];
if(!P.length){SEL=null;dt.style.display='none';if(CH.c4){CH.c4.destroy();delete CH.c4}return}
dt.style.display='';var PT=agg(P,function(){return'a'})[0];
$('dh').textContent='Part: '+SEL+' (Class '+cls(SEL)+')  |  Pickup '+fmt(PT.pick)+'  |  Loss '+fmt(PT.loss)+'  |  PPM '+fmt(PT.ppm);
var DY=agg(P,function(r){return gk(r,g)}).sort(byk);combo('c4',DY);$('hdy').textContent=PL+' wise (this part)';
tbl('tdy',[['k',PL]].concat(N),DY,tg);
tbl('tmo',[['k','Model'],['mcs','Machine'],['loc','Stage-Pos']].concat(N,[['act','Action taken']]),agg(P,function(r){return r.md}),tg);
tbl('tsl',[['md','Model'],['mc','Machine'],['loc','Stage-Pos']].concat(N,[['act','Action taken']]),agg(P,function(r){return r.md+'|'+r.mc+'|'+r.stage+'|'+r.pos}),tg)}
if(window.Chart)Chart.defaults.animation=false;
var AC=0,DS=0,ACT={},AKF={tp:function(r){return $('gp').value==='s'?'S|'+r.k:'P|'+r.part},tmo:function(r){return'M|'+SEL+'|'+r.k},tsl:function(r){return'X|'+SEL+'|'+r.k}};
var TAB='dash',TS={k:'',d:1},LIM=500,REM={};
var TC=[['Name','Name'],['Name2','Name2'],['PartName','PartName'],['Stage','Stage'],['Pos','Pos'],['PickupCount','PickupCount'],['RejectParts','RejectParts'],['PickupMiss','PickupMiss'],['ErrorParts','ErrorParts'],['DislodgedParts','DislodgedParts'],['AddedUp','Added Up'],['Line','Line'],['ABC','ABC Indicator'],['PPM','PPM'],['Pct','%']];
var NK={PickupCount:1,RejectParts:1,PickupMiss:1,ErrorParts:1,DislodgedParts:1,AddedUp:1,PPM:1,Pct:1};
function lnat(a,b){return String(a).localeCompare(String(b),undefined,{numeric:true})}
function cmpv(a,b){if(typeof a==='string'&&typeof b==='string'&&a!==''&&b!==''&&!isNaN(+a)&&!isNaN(+b)){a=+a;b=+b}return a>b?1:a<b?-1:0}
function buildTabs(){var ls={};R.forEach(function(r){ls[r.line]=1});var L=Object.keys(ls).sort(lnat);
if(TAB.indexOf('L:')===0&&L.indexOf(TAB.slice(2))<0)TAB='dash';
var B=function(id,t){return'<button class="tb'+(TAB===id?' on':'')+'" data-t="'+esc(id)+'">'+esc(t)+'</button>'};
$('tabs').innerHTML=B('dash','Dashboard')+L.map(function(l){return B('L:'+l,l)}).join('')+B('all','Consolidated')+B('sum','PPM Summary')}
function tabName(){return TAB==='all'?'Consolidated':TAB==='sum'?'PPM_Summary':TAB==='dash'?'Dashboard':TAB.slice(2)}
function showView(){var t=TAB.indexOf('L:')===0||TAB==='all';$('v_dash').style.display=TAB==='dash'?'':'none';$('v_tbl').style.display=t?'':'none';$('v_sum').style.display=TAB==='sum'?'':'none';
$('vt').textContent=TAB==='dash'?'Dashboard':TAB==='all'?'Consolidated – all lines':TAB==='sum'?'PPM Summary':'Line '+TAB.slice(2)}
function trows(F,line,srt){var A=F.filter(function(r){return!line||r.line===line}).map(function(r){var l=loss(r),p=pp(l,r.pick);
return{Name:r.mcf||r.mc,Name2:r.md,PartName:r.part,Stage:(r.stage===''||isNaN(+r.stage))?r.stage:+r.stage,Pos:r.pos,PickupCount:r.pick,RejectParts:r.rej,PickupMiss:r.miss,ErrorParts:r.err,DislodgedParts:r.dis,AddedUp:l,Line:r.line,ABC:cls(r.part),PPM:p,Pct:p/1e4}});
if(srt&&srt.k)A.sort(function(a,b){return cmpv(a[srt.k],b[srt.k])*srt.d});return A}
function consRows(F){return trows(F,'',{k:'AddedUp',d:-1})}
function viewRows(F){var line=TAB.indexOf('L:')===0?TAB.slice(2):'';return TAB==='all'&&!TS.k?consRows(F):trows(F,line,TS.k?TS:null)}
function tot(A){var t={n:A.length,p:0,rj:0,ms:0,er:0,ds:0,l:0};A.forEach(function(r){t.p+=r.PickupCount;t.rj+=r.RejectParts;t.ms+=r.PickupMiss;t.er+=r.ErrorParts;t.ds+=r.DislodgedParts;t.l+=r.AddedUp});t.ppm=pp(t.l,t.p);return t}
function renderTab(F,tg){
if(TAB==='sum'){renderSum(F,tg);return}
var A=viewRows(F),T=tot(A),C=function(l,v,c){return'<div class="k"><span>'+l+'</span><b'+(c?' class="'+c+'"':'')+'>'+v+'</b></div>'};
$('ts1').innerHTML=C('Rows',fmt(T.n))+C('Pickup',fmt(T.p))+C('Reject',fmt(T.rj))+C('Pickup miss',fmt(T.ms))+C('Error',fmt(T.er))+C('Dislodged',fmt(T.ds))+C('Added Up',fmt(T.l))+C('PPM',fmt(T.ppm),T.ppm>tg?'bad':'good')+C('%',(T.ppm/1e4).toFixed(2));
var h='<tr>'+TC.map(function(c){return'<th data-k="'+c[0]+'">'+c[1]+(TS.k===c[0]?(TS.d<0?' ▼':' ▲'):(!TS.k&&TAB==='all'&&c[0]==='AddedUp'?' ▼':''))+'</th>'}).join('')+'</tr>';
A.slice(0,LIM).forEach(function(r){h+='<tr>'+TC.map(function(c){var v=r[c[0]];
if(c[0]==='PPM')return'<td class="'+(v>tg?'bad':'good')+'">'+fmt(v)+'</td>';
if(c[0]==='Pct')return'<td>'+v.toFixed(2)+'</td>';
if(c[0]==='ABC')return'<td><span class="bx '+cc(v)+'">'+esc(v)+'</span></td>';
if(c[0]==='AddedUp')return'<td><b>'+fmt(v)+'</b></td>';
return'<td>'+(typeof v==='number'?fmt(v):esc(v))+'</td>'}).join('')+'</tr>'});
$('tv').innerHTML=A.length?h:'<tr><td>No data for this view – attach XML files or change the filters.</td></tr>';
$('mo').innerHTML=A.length>LIM?'<button class="s" data-m="1">Show 500 more</button><button class="s" data-m="all">Show all '+fmt(A.length)+' rows</button><div class="sub" style="margin-top:6px">Showing '+fmt(LIM)+' of '+fmt(A.length)+' rows. Export always includes every row.</div>':''}
function mkS(md,ln,cl,al,k,t){return{Model:md,Machine:ln,A:pp(cl.A[1],cl.A[0]),B:pp(cl.B[1],cl.B[0]),C:pp(cl.C[1],cl.C[0]),NA:pp(cl['N/A'][1],cl['N/A'][0]),All:pp(al[1],al[0]),k:k,tot:t,hasNA:cl['N/A'][0]>0}}
function sumRows(F){var m=$('sgm').value==='m',G={};
F.forEach(function(r){var k=m?r.line+'|'+r.md:r.line,o=G[k];if(!o)o=G[k]={line:r.line,md:{},cl:{A:[0,0],B:[0,0],C:[0,0],'N/A':[0,0]},al:[0,0]};
var l=loss(r),c=cls(r.part);o.md[r.md]=1;o.cl[c][0]+=r.pick;o.cl[c][1]+=l;o.al[0]+=r.pick;o.al[1]+=l});
var O={cl:{A:[0,0],B:[0,0],C:[0,0],'N/A':[0,0]},al:[0,0]};
var rows=Object.keys(G).sort(lnat).map(function(k){var o=G[k];['A','B','C','N/A'].forEach(function(c){O.cl[c][0]+=o.cl[c][0];O.cl[c][1]+=o.cl[c][1]});O.al[0]+=o.al[0];O.al[1]+=o.al[1];return mkS(Object.keys(o.md).sort().join(', '),o.line,o.cl,o.al,k)});
if(rows.length)rows.push(mkS('','Overall_PPM',O.cl,O.al,'__all',1));return rows}
function sumCols(rows){var na=rows.some(function(r){return r.hasNA}),c=[['Model','Model'],['Machine','Machine'],['A','A Class PPM'],['B','B Class PPM'],['C','C Class PPM']];
if(na)c.push(['NA','N/A Class PPM']);c.push(['All','Overall PPM'],['A%','A Class PPM (%)'],['B%','B Class PPM (%)'],['C%','C Class PPM (%)']);
if(na)c.push(['NA%','N/A Class PPM (%)']);c.push(['All%','Overall PPM (%)'],['Nm','Name'],['Rm','Remarks']);return c}
function sval(r,k){return k.slice(-1)==='%'?Math.round(r[k.slice(0,-1)]/100)/100:r[k]}
function sumData(F){var rows=sumRows(F),cols=sumCols(rows);return{H:cols.map(function(c){return c[1]}),D:rows.map(function(r){return cols.map(function(c){var k=c[0];
if(k==='Nm'||k==='Rm')return r.tot?'':(REM[r.k+':'+k]||'');if(k==='Model'||k==='Machine')return r[k];var v=sval(r,k);return k.slice(-1)==='%'?v:Math.round(v)})})}}
function renderSum(F,tg){var rows=sumRows(F),cols=sumCols(rows);
var h='<tr>'+cols.map(function(c){return'<th style="cursor:default">'+c[1]+'</th>'}).join('')+'</tr>';
rows.forEach(function(r){h+='<tr'+(r.tot?' class="gh"':'')+'>'+cols.map(function(c){var k=c[0];
if(k==='Nm'||k==='Rm')return r.tot?'<td></td>':'<td><input class="ri" data-rk="'+esc(r.k+':'+k)+'" value="'+esc(REM[r.k+':'+k]||'')+'"></td>';
if(k==='Model'||k==='Machine')return'<td>'+esc(r[k])+'</td>';
var v=sval(r,k);if(k.slice(-1)==='%')return'<td>'+v.toFixed(2)+'</td>';
return'<td class="'+(v>tg?'bad':'good')+'">'+fmt(v)+'</td>'}).join('')+'</tr>'});
$('ts').innerHTML=rows.length?h:'<tr><td>No data – attach XML files.</td></tr>';
var L=rows.filter(function(r){return!r.tot}),tx=getComputedStyle(document.body).color,gr='rgba(128,128,128,.25)',ml=$('sgm').value==='m';
mk('c8',{type:'bar',data:{labels:L.map(function(r){return r.Machine+(ml?' · '+r.Model:'')}),datasets:[['A','A class','#e5484d'],['B','B class','#e08a00'],['C','C class','#2f9e6f'],['All','Overall','#3b6cf6']].map(function(d){return{label:d[1],data:L.map(function(r){return Math.round(r[d[0]])}),backgroundColor:d[2]}})},
options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{labels:{color:tx}}},scales:{x:{ticks:{color:tx},grid:{color:gr}},y:{beginAtZero:true,title:{display:true,text:'PPM',color:tx},ticks:{color:tx},grid:{color:gr}}}}})}
function trow(r){return TC.map(function(c){var v=r[c[0]];return c[0]==='PPM'?Math.round(v):c[0]==='Pct'?Math.round(v*100)/100:v})}
function mkSheet(A,wt){var D=[];if(wt)D.push(TC.map(function(){return null}));D.push(TC.map(function(c){return c[1]}));A.forEach(function(r){D.push(trow(r))});
var ws=XLSX.utils.aoa_to_sheet(D),e=A.length+(wt?2:1);
if(wt){var T=tot(A);[['F',T.p],['G',T.rj],['H',T.ms],['I',T.er],['J',T.ds],['K',T.l]].forEach(function(x){ws[x[0]+'1']={t:'n',f:'SUBTOTAL(9,'+x[0]+'3:'+x[0]+e+')',v:x[1]}});
ws.N1={t:'n',f:'K1/F1*1000000',v:Math.round(T.ppm)};ws.O1={t:'n',f:'K1/F1*100',v:T.p?T.l/T.p*100:0}}
ws['!ref']='A1:O'+e;ws['!autofilter']={ref:'A'+(wt?2:1)+':O'+e};
ws['!cols']=[20,28,18,7,6,12,12,11,11,15,10,8,13,9,8].map(function(w){return{wch:w}});return ws}
function sumSheet(F){var s=sumData(F),ws=XLSX.utils.aoa_to_sheet([s.H].concat(s.D));ws['!cols']=s.H.map(function(h){return{wch:h==='Model'?34:h==='Remarks'?26:15}});return ws}
function wbFrom(L){var wb=XLSX.utils.book_new();L.forEach(function(x){XLSX.utils.book_append_sheet(wb,x[1],x[0].replace(/[\\\/?*\[\]:]/g,'_').slice(0,31))});return wb}
function rng(F){var d=F.map(function(r){return r.day}).filter(function(x){return x!=='Unknown'}).sort();if(!d.length)return stamp();var f=function(s){var p=s.split('-');return p[2]+'_'+p[1]+'_'+p[0]};return f(d[0])+'_TO_'+f(d[d.length-1])}
function csvSave(nm,H,D){var q=function(v){v=String(v);return/[",\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v};
dl(nm+'.csv',new Blob(['\ufeff'+H.map(q).join(',')+'\n'+D.map(function(r){return r.map(q).join(',')}).join('\n')],{type:'text/csv;charset=utf-8'}))}
function needX(){if(!window.XLSX){alert('Excel library not loaded – use CSV instead.');return true}return false}
function noData(){alert('No data to export.')}
$('ec').onclick=function(){if(TAB==='dash')return expDashCsv();var F=flt(),nm=rng(F)+'_'+tabName();
if(TAB==='sum'){var s=sumData(F);if(!s.D.length)return noData();csvSave(nm,s.H,s.D)}
else{var A=viewRows(F);if(!A.length)return noData();csvSave(nm,TC.map(function(c){return c[1]}),A.map(trow))}};
$('ex').onclick=function(){if(TAB==='dash')return expDashXlsx();if(needX())return;var F=flt(),nm=rng(F)+'_'+tabName();
if(TAB==='sum'){if(!sumRows(F).length)return noData();XLSX.writeFile(wbFrom([['PPM Summary',sumSheet(F)]]),nm+'.xlsx')}
else{var A=viewRows(F);if(!A.length)return noData();XLSX.writeFile(wbFrom([[TAB==='all'?'Consolidated':TAB.slice(2),mkSheet(A,TAB==='all')]]),nm+'.xlsx')}};
$('exa').onclick=function(){if(needX())return;var F=flt();if(!F.length)return noData();var ls={};F.forEach(function(r){ls[r.line]=1});
var L=Object.keys(ls).sort(lnat).map(function(l){return[l,mkSheet(trows(F,l,null),false)]});
L.push(['Consolidated',mkSheet(consRows(F),true)]);L.push(['PPM Summary',sumSheet(F)]);XLSX.writeFile(wbFrom(L),rng(F)+'.xlsx')};
$('tabs').onclick=function(e){var b=e.target.closest('[data-t]');if(b){TAB=b.getAttribute('data-t');TS={k:'',d:1};LIM=500;render()}};
$('tv').onclick=function(e){var k=e.target.getAttribute('data-k');if(!k)return;
if(TS.k===k)TS.d=-TS.d;else if(!TS.k&&TAB==='all'&&k==='AddedUp')TS={k:k,d:1};else TS={k:k,d:NK[k]?-1:1};render()};
$('mo').onclick=function(e){var m=e.target.getAttribute('data-m');if(!m)return;LIM=m==='all'?1e9:LIM+500;render()};
$('ts').oninput=function(e){var k=e.target.getAttribute('data-rk');if(k){REM[k]=e.target.value;try{localStorage.setItem('smt_ppm_rem_v1',JSON.stringify(REM))}catch(er){}}};
$('th').onclick=function(){var d=document.documentElement,cur=d.getAttribute('data-theme')||(window.matchMedia&&matchMedia('(prefers-color-scheme:dark)').matches?'dark':'light'),n=cur==='dark'?'light':'dark';d.setAttribute('data-theme',n);try{localStorage.setItem('smt_theme',n)}catch(e){}render()};
$('sb').onclick=function(){var L=document.querySelector('.lay');if(window.matchMedia&&matchMedia('(max-width:900px)').matches)L.classList.toggle('sbo');else L.classList.toggle('nosb')};
$('bk').onclick=$('sx').onclick=function(){document.querySelector('.lay').classList.remove('sbo')};
$('tl2').onclick=pickEv;$('pr').onclick=function(){window.print()};
var pT=null;window.addEventListener('beforeprint',function(){var d=document.documentElement;pT=d.getAttribute('data-theme');d.setAttribute('data-theme','light');render()});
window.addEventListener('afterprint',function(){var d=document.documentElement;if(pT)d.setAttribute('data-theme',pT);else d.removeAttribute('data-theme');render()});
function dmy(s){var p=s.split('-');return p[2]+'-'+p[1]+'-'+p[0]}
function ctxSet(F,tg){var d=F.map(function(r){return r.day}).filter(function(x){return x!=='Unknown'}).sort(),a=[];
a.push(d.length?'Data: '+dmy(d[0])+(d[d.length-1]!==d[0]?' to '+dmy(d[d.length-1]):''):'No data');
a.push($('sl').value?'Line '+$('sl').value:'All lines');a.push($('sm').value||'All models');a.push($('sc').value||'All machines');if($('scl').value)a.push('Class '+$('scl').value);
a.push('Target '+fmt(tg)+' PPM');$('ctx').textContent=a.join('  ·  ');$('gen').textContent='Generated '+new Date().toLocaleString('en-GB')}
try{var tm=localStorage.getItem('smt_theme');if(tm)document.documentElement.setAttribute('data-theme',tm)}catch(e){}
try{REM=JSON.parse(localStorage.getItem('smt_ppm_rem_v1')||'{}')}catch(e){}
try{ACT=JSON.parse(localStorage.getItem('smt_ppm_act_v1')||'{}')}catch(e){}
document.addEventListener('input',function(e){var t=e.target,k=t.getAttribute&&t.getAttribute('data-ak');if(k==null)return;
if(t.value)ACT[k]=t.value;else delete ACT[k];try{localStorage.setItem('smt_ppm_act_v1',JSON.stringify(ACT))}catch(er){}
[].forEach.call(document.querySelectorAll('input[data-ak]'),function(o){if(o!==t&&o.getAttribute('data-ak')===k)o.value=t.value})});
function dayList(){var s={};R.forEach(function(r){if(r.day!=='Unknown')s[r.day]=1});return Object.keys(s).sort()}
function dpt(d){var p=d.split('-');return p[2]+'.'+p[1]+'.'+p[0]}
function dateBar(){var m=$('gm').value,ds=dayList(),cur=(m==='d'||m==='w'||m==='h')?$('pdy').value:'';
$('qd').value=cur;if(ds.length){$('qd').min=ds[0];$('qd').max=ds[ds.length-1]}
var h='<button class="s dc'+(m==='a'?' on':'')+'" data-d="">All dates</button>'+ds.map(function(d){return'<button class="s dc'+(m==='d'&&cur===d?' on':'')+'" data-d="'+d+'">'+dpt(d)+'</button>'}).join('');
if($('dchips').getAttribute('data-h')!==h){$('dchips').innerHTML=h;$('dchips').setAttribute('data-h',h)}}
function setDay(d){if(d){$('gm').value='d';$('pdy').value=d}else{$('gm').value='a'}render()}
function stepDay(n){var ds=dayList(),cur=$('pdy').value||ds[ds.length-1];if(!ds.length)return;var c=n<0?ds.filter(function(x){return x<cur}).pop():ds.filter(function(x){return x>cur})[0];if(c)setDay(c)}
$('qd').onchange=function(){setDay(this.value)};
$('dchips').onclick=function(e){var b=e.target.closest('[data-d]');if(b)setDay(b.getAttribute('data-d'))};
$('dp').onclick=function(){stepDay(-1)};$('dn').onclick=function(){stepDay(1)};
function rowsOut(){return flt().map(function(r){var l=loss(r);return{Date:r.day,Class:cls(r.part),'Action Taken':ACT['P|'+r.part]||'',Line:r.line,Machine:r.mc,Model:r.md,Part:r.part,Stage:r.stage,Pos:r.pos,From:fd(r.f),To:fd(r.t),PickupCount:r.pick,PickupMiss:r.miss,ErrorParts:r.err,RejectParts:r.rej,DislodgedParts:r.dis,Loss:l,PPM:Math.round(pp(l,r.pick)),File:r.file}})}
function dl(n,b){var a=document.createElement('a');a.href=URL.createObjectURL(b);a.download=n;document.body.appendChild(a);a.click();setTimeout(function(){a.remove();URL.revokeObjectURL(a.href)},500)}
function stamp(){var d=new Date();return d.getFullYear()+p2(d.getMonth()+1)+p2(d.getDate())+'_'+p2(d.getHours())+p2(d.getMinutes())}
function so(o,h,k,loc,ak){var x={};x[h]=k;if(loc){x.Class=o.cls;x.Machine=o.mcs;x['Stage-Pos']=o.loc}x.Pickup=o.pick;x.PickupMiss=o.miss;x.ErrorParts=o.err;x.RejectParts=o.rej;x.DislodgedParts=o.dis;x.Loss=o.loss;x.PPM=Math.round(o.ppm);if(ak!==undefined)x['Action Taken']=ACT[ak]||'';return x}
function expDashCsv(){var D=rowsOut();if(!D.length){alert('No data to export.');return}var ks=Object.keys(D[0]);
var q=function(v){v=String(v);return/[",\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v};
dl('smt_drop_ppm_'+stamp()+'.csv',new Blob(['\ufeff'+ks.join(',')+'\n'+D.map(function(r){return ks.map(function(k){return q(r[k])}).join(',')}).join('\n')],{type:'text/csv;charset=utf-8'}))};
function expDashXlsx(){var D=rowsOut(),F=flt();if(!D.length){alert('No data to export.');return}if(!window.XLSX){alert('Excel library not loaded – use CSV instead.');return}
var wb=XLSX.utils.book_new(),mp=+$('mn').value||0;
var add=function(n,a){XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(a),n)};
add('Part wise',agg(F,function(r){return r.part}).filter(function(o){return o.pick>=mp}).sort(function(a,b){return b.ppm-a.ppm}).map(function(o){return so(o,'Part',o.k,1,'P|'+o.k)}));
add('Part+Machine+Stage+Pos',agg(F,function(r){return r.mc+'|'+r.stage+'|'+r.pos+'|'+r.part}).filter(function(o){return o.pick>=mp}).sort(function(a,b){return b.ppm-a.ppm}).map(function(o){var x=so(o,'Part',o.part,1,'S|'+o.k);x.Machine=o.mc;return x}));
add('Machine wise',agg(F,function(r){return r.mc}).map(function(o){return so(o,'Machine',o.k)}));
add('Model wise',agg(F,function(r){return r.md}).map(function(o){return so(o,'Model',o.k)}));
var g=GM();add('Period wise',agg(F,function(r){return gk(r,g)}).sort(byk).map(function(o){return so(o,'Period',o.k)}));
if(SEL){var P=F.filter(function(r){return r.part===SEL});add('Sel part - Period',agg(P,function(r){return gk(r,g)}).sort(byk).map(function(o){return so(o,'Period',o.k)}));add('Sel part - Model',agg(P,function(r){return r.md}).map(function(o){return so(o,'Model',o.k,1,'M|'+SEL+'|'+o.k)}));add('Sel part - Model+Pos',agg(P,function(r){return r.md+'|'+r.mc+'|'+r.stage+'|'+r.pos}).map(function(o){return so(o,'Model',o.md,1,'X|'+SEL+'|'+o.k)}))}
add('Class summary',agg(F,function(r){return cls(r.part)}).sort(function(a,b){return a.ord-b.ord}).map(function(o){var x=so(o,'Class',o.k);x.Parts=o.np;return x}));
var CW=[],PW=agg(F,function(r){return r.part}).filter(function(o){return o.pick>=mp});['A','B','C','N/A'].forEach(function(c){PW.filter(function(o){return o.cls===c}).sort(function(a,b){return b.loss-a.loss||b.ppm-a.ppm}).forEach(function(o){CW.push(so(o,'Part',o.k,1,'P|'+o.k))})});add('Class wise parts',CW);
add('Details',D);XLSX.writeFile(wb,'smt_drop_ppm_'+stamp()+'.xlsx')};
$('fi').onchange=function(){load([].map.call(this.files,function(f){return{f:f,p:f.webkitRelativePath||f.name}}));this.value=''};
$('fi2').onchange=function(){load([].map.call(this.files,function(f){return{f:f,p:f.name}}));this.value=''};
$('bf').onclick=function(){$('fi').click()};$('bx').onclick=function(){$('fi2').click()};
$('bc').onclick=function(){$('fc').click()};$('fc').onchange=function(){if(this.files[0])loadClass(this.files[0]);this.value=''};
$('tl').onclick=pickEv;$('tcl').onclick=pickEv;
$('fl').onclick=function(e){if(ROLE!=='admin')return;var f=e.target.getAttribute('data-f');if(f){delete FILES[f];sync()}};
$('clr').onclick=function(){if(ROLE!=='admin')return;FILES={};sync()};
$('rs').onclick=function(){['sl','sm','sc','scl','sp','d1','d2','pdy','pmo','phr'].forEach(function(i){$(i).value=''});$('gm').value=dayList().length?'d':'a';render()};
function dzSet(z,fn){['dragover','dragenter'].forEach(function(t){z.addEventListener(t,function(e){e.preventDefault();z.classList.add('on')})});z.addEventListener('dragleave',function(){z.classList.remove('on')});z.addEventListener('drop',function(e){e.preventDefault();z.classList.remove('on');fn(e.dataTransfer)})}
dzSet($('dz'),function(dt){dropItems(dt).then(load)});
dzSet($('cz'),function(dt){if(ROLE!=='admin')return;var f=[].filter.call(dt.files,function(x){return/\.(xlsx|xlsm|xls)$/i.test(x.name)})[0];if(f)loadClass(f);else alert('Please drop an Excel file (.xlsx or .xlsm).')});
for(var h=0;h<24;h++)$('phr').add(new Option(p2(h)+':00',h));$('phr').add(new Option('All hours',''),0);$('phr').value='';
['sl','sm','sc','scl','sp','d1','d2','gm','gp','tg','mn','cm','ce','cr','cd','pdy','pmo','phr','sgm'].forEach(function(i){$(i).onchange=render;$(i).oninput=render});
$('dx').onclick=function(){SEL=null;render()};
try{var sv0=localStorage.getItem(SK);if(sv0)FILES=unpack(sv0)}catch(e){}
try{var cs=JSON.parse(localStorage.getItem(CK)||'null');if(cs&&cs.m){CL=cs.m;CLN=cs.n}}catch(e){}
var USERS={karthi:{p:'1234',r:'admin'},operator:{p:'1',r:'operator'}},AK='smt_ppm_auth',bv=$('bgv');
function enter(r,u){ROLE=r;$('upd').open=(r!=='admin'||!Object.keys(FILES).length);document.body.className=r==='admin'?'':'op';$('login').style.display='none';$('app').style.display='';$('who').textContent=u+' ('+(r==='admin'?'Admin':'Operator')+')';try{bv.pause()}catch(e){}sync()}
$('lf').onsubmit=function(e){e.preventDefault();var u=$('lu').value.trim().toLowerCase(),ok=Object.prototype.hasOwnProperty.call(USERS,u)&&USERS[u].p===$('lp').value;
if(!ok){$('le').textContent='Invalid username or password.';return}
$('le').textContent='';try{($('lr').checked?localStorage:sessionStorage).setItem(AK,JSON.stringify({u:u,r:USERS[u].r}))}catch(er){}
enter(USERS[u].r,u)};
$('ey').onclick=function(){var p=$('lp');p.type=p.type==='password'?'text':'password'};
$('fg').onclick=function(){alert('Please contact your Line QA Supervisor to reset your password.')};
$('lo').onclick=function(){try{localStorage.removeItem(AK);sessionStorage.removeItem(AK)}catch(e){}ROLE=null;document.body.className='';$('app').style.display='none';$('login').style.display='flex';$('lu').value='';$('lp').value='';$('lp').type='password';try{bv.play()}catch(e){}};
bv.muted=true;var pr=bv.play();if(pr&&pr.catch)pr.catch(function(){});
var au=null;try{au=JSON.parse(localStorage.getItem(AK)||sessionStorage.getItem(AK)||'null')}catch(e){}
if(au&&Object.prototype.hasOwnProperty.call(USERS,au.u)&&USERS[au.u].r===au.r)enter(au.r,au.u);
