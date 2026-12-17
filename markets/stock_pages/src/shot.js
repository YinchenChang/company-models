const {chromium}=require('playwright');(async()=>{const b=await chromium.launch();const p=await b.newPage({viewport:{width:1000,height:900}});
await p.goto('file://'+process.argv[2]);const h=await p.evaluate(()=>document.body.scrollHeight);console.log('h',h);
const n=Math.ceil(h/2600);for(let i=0;i<n;i++){await p.screenshot({fullPage:true,path:`${process.argv[3]}_${i}.png`,clip:{x:0,y:i*2600,width:1000,height:Math.min(2600,h-i*2600)}});}
await b.close()})();
