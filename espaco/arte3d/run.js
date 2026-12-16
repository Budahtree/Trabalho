const {chromium}=require('playwright');const fs=require('fs');
(async()=>{const b=await chromium.launch({args:['--use-gl=angle','--use-angle=swiftshader','--enable-unsafe-swiftshader']});const pg=await b.newPage();pg.on('pageerror',e=>console.log('PE',e.message));pg.on('console',m=>console.log('C',m.text()));
await pg.goto('http://localhost:8765/render.html');await pg.waitForFunction(()=>window.ready,null,{timeout:60000});
const N=+process.argv[2]||32;const out=await pg.evaluate(N=>renderAll(N),N);
fs.mkdirSync('out',{recursive:true});const sv=(n,u)=>fs.writeFileSync('out/'+n,Buffer.from(u.split(',')[1],'base64'));
for(const k in out.ships)out.ships[k].forEach((u,i)=>sv(`s_${k}_${i}.png`,u));for(const k in out.enemies)out.enemies[k].forEach((u,i)=>sv(`e_${k}_${i}.png`,u));
sv('station.png',out.station);sv('bg.jpg',out.bg);out.clouds.forEach((u,i)=>sv('cloud'+i+'.png',u));await b.close()})();
