const {chromium}=require('playwright');const fs=require('fs');
const SH={pirilampo:['interceptor','#dfe8f5','#3aa0ff'],abelha:['garra','#ffd75a','#ff7a3a'],joaninha:['pesado','#d0503a','#ffb340'],louva:['falcao','#7be38a','#1f7a44'],aranha:['raia','#9a6ad8','#e0405a'],escaravelho:['corveta','#4a6a8a','#9fd8ff'],libelula:['agulha','#7affd4','#2a9a90'],grilo:['bombardeiro','#b6f24a','#4a6a2a'],formiga:['corveta','#ffb340','#6a4214'],borboleta:['raia','#ff7ab0','#ffd75a'],vespa:['interceptor','#f0b020','#2a1d10'],caracol:['colosso','#e0a35a','#7b4a2c'],ourico:['bombardeiro','#a07050','#5a3a24',1],coruja:['falcao','#c9a8ff','#ffcf3a'],sapo:['delta','#4cbc4a','#ffd75a'],morcego:['asa','#4a3a5a','#ff4a5a'],toupeira:['pesado','#8a7a6a','#f0b0a0'],cigarra:['delta','#ffe14a','#3a8a5a'],centopeia:['interceptor','#e0702a','#8a2a10'],fada:['raia','#ff6aa8','#a0306a'],magnetar:['corveta','#5a8ab8','#e8b020'],tita:['colosso','#8a8f96','#c8352a'],sombra:['asa','#3a3e48','#7a5aff'],rei:['falcao','#e8c050','#6a2a8a'],quasar:['agulha','#e8ecf2','#ff4a8a'],orion:['colosso','#6a7a5a','#e0e0d0'],leviata:['colosso','#1e5a5a','#40d0c0'],arauto:['asa','#f2e6c0','#c8352a']};
const ENG={libelula:0x7affd4,borboleta:0xff96dc,fada:0xff96dc,coruja:0xc8a0ff,morcego:0xff5064,sombra:0xa078ff,quasar:0xff78c8,cigarra:0xfff078,leviata:0x50f0dc,aranha:0xff6080,sapo:0xb0ff60,pirilampo:0x60c8ff,libelula2:0};
const EN={esporo:[34,80],traca:[28,80],besouro:[26,80],caracol:[28,80],pirata:[44,80],sapo:[62,160],leviata:[62,160],guardiao:[34,160]};
(async()=>{const b=await chromium.launch({args:['--use-gl=angle','--use-angle=swiftshader','--enable-unsafe-swiftshader']});const pg=await b.newPage();pg.on('pageerror',e=>console.log('PE',e.message));
await pg.goto('http://localhost:8765/render2.html');await pg.waitForFunction(()=>window.ready,null,{timeout:60000});
fs.mkdirSync('out2',{recursive:true});const sv=(n,u)=>fs.writeFileSync('out2/'+n,Buffer.from(u.split(',')[1],'base64'));
const only=process.argv[2]||'all';
if(only==='all'||only==='ships')for(const k in SH){const [fam,a,acc,spk]=SH[k];const u=await pg.evaluate(([k,fam,a,acc,spk,eng,i])=>{const {FAM,P3,shot,THREE}=R3;const c=new THREE.Color(a),gr=new THREE.Color('#5a5e66');c.lerp(gr,.45).multiplyScalar(.42);const p=P3(c.getStyle(),acc,eng,100+i*7);p.spk=spk;const r=[];for(let j=0;j<32;j++)r.push(shot(FAM[fam](p),48,96,j/32*Math.PI*2));return r},[k,fam,a,acc,spk||0,ENG[k]||0xff9a40,Object.keys(SH).indexOf(k)]);u.forEach((x,j)=>sv(`s_${k}_${j}.png`,x))}
if(only==='all'||only==='enemies'){for(const k in EN){const [sz,px]=EN[k];const u=await pg.evaluate(([k,sz,px])=>{const {ENEMY2,shot}=R3;const r=[];for(let j=0;j<32;j++)r.push(shot(ENEMY2[k](),sz,px,j/32*Math.PI*2));return r},[k,sz,px]);u.forEach((x,j)=>sv(`e_${k}_${j}.png`,x))}
 sv('e_cofre_0.png',await pg.evaluate(()=>R3.shot(R3.ENEMY2.cofre(),24,80,0)))}
if(only==='all'||only==='world'){
 sv('station.png',await pg.evaluate(()=>R3.shot(R3.station(),110,384,0)));
 const BG=[[['#0d1f57','#73204f','#e6732a'],[.66,.38]],[['#1a3a2a','#2a6a70','#c8a040'],[.3,.62]],[['#3a1810','#7a2a18','#ff9a40'],[.6,.7]],[['#1a1040','#5a2080','#40a0ff'],[.35,.3]]];
 for(let i=0;i<BG.length;i++)sv('bg'+i+'.png',await pg.evaluate(([P,g,i])=>R3.background(1024,1.3+i*2.1,[...P,g]),[BG[i][0],BG[i][1],i]));
 const CL=[['#ffcf90','#7a3a18'],['#9fc8ff','#283a7a'],['#e8a0ff','#4a1a5a'],['#9fffd0','#1a5a4a']];
 for(let i=0;i<CL.length;i++)sv('cloud'+i+'.png',await pg.evaluate(([a,c,i])=>R3.cloud(384,1.3+i*3.8,a,c),[CL[i][0],CL[i][1],i]))}
await b.close()})();
