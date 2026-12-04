// Google広告透明性センターで、ドメインごとの広告の有無を調べる（日本）。
// 使い方: node google_ads.js domains.json out.json
const { chromium } = require('playwright');
const fs=require('fs'); const [inf,outf]=process.argv.slice(2);
const D=JSON.parse(fs.readFileSync(inf));
(async()=>{const b=await chromium.launch(); const out={};
 for(const d of D){const p=await b.newPage({locale:'ja-JP'});
  try{await p.goto('https://adstransparency.google.com/?region=JP&domain='+d,{waitUntil:'domcontentloaded',timeout:60000});
   await p.waitForTimeout(12000);
   const t=await p.innerText('body');
   const m=t.match(/([\d,]+)\s*(件の広告|ads?)/);
   const adv=[...new Set([...t.matchAll(/(?:^|\n)([^\n]{2,40})\n(?:確認済み|Verified)/g)].map(x=>x[1]))];
   out[d]={count:m?m[1]:'',none:/広告は見つかりません|No ads/.test(t),advertisers:adv,head:t.replace(/\s+/g,' ').slice(0,400)};
  }catch(e){out[d]={err:e.message.split('\n')[0]};}
  console.log(d,JSON.stringify(out[d]).slice(0,300)); await p.close(); fs.writeFileSync(outf,JSON.stringify(out,null,1));}
 await b.close();})();
