// ターゲット各社の名前で Meta広告ライブラリ（日本・配信中と終了）を検索し、JSONに保存する。
// 使い方: node meta_search.js targets.json out.json
const { chromium } = require('playwright');
const fs = require('fs');
const [tf, outf] = process.argv.slice(2);
const T = JSON.parse(fs.readFileSync(tf));
function parse(t){
  const parts=t.split('広告の詳細を見る'); const ads=[];
  for(let i=1;i<parts.length;i++){
    const prev=parts[i-1];
    const id=[...prev.matchAll(/ライブラリID[:：]\s*(\d+)/g)].pop();
    const dt=[...prev.matchAll(/(\d{4}\/\d{2}\/\d{2})(?:\s*[-～〜]\s*(\d{4}\/\d{2}\/\d{2}))?/g)].pop();
    const status=/非アクティブ/.test(prev.split('\n').slice(-30).join('\n'))?'終了':'配信中';
    let lines=parts[i].split('\n').map(s=>s.replace(/​/g,'').trim()).filter(Boolean);
    const si=lines.indexOf('スポンサー広告'); const adv=si>0?lines[si-1]:lines[0];
    let body=lines.slice(si+1); const end=body.findIndex(l=>/^(アクティブ|非アクティブ)$/.test(l)||l.startsWith('ライブラリID'));
    if(end>=0) body=body.slice(0,end);
    ads.push({id:id&&id[1],start:dt&&dt[1],end:dt&&dt[2]||'',status,advertiser:adv,text:body.join(' ').replace(/[\ud800-\udfff]/g,'').slice(0,400)});
  }
  return ads;
}
(async()=>{
  const b=await chromium.launch(); const out={};
  for(const t of T){
    out[t.no]={name:t.name,queries:{}};
    for(const q of t.q){
      const p=await b.newPage({locale:'ja-JP'});
      const url='https://www.facebook.com/ads/library/?active_status=all&ad_type=all&country=JP&q='+encodeURIComponent(q)+'&search_type=keyword_exact_phrase&media_type=all';
      let ads=[],none=false,err='';
      try{
        await p.goto(url,{waitUntil:'domcontentloaded',timeout:60000});
        try{await p.waitForFunction(()=>/ライブラリID|一致する広告はありません/.test(document.body.innerText),{timeout:30000});}catch(e){}
        await p.waitForTimeout(2500);
        for(let s=0;s<4;s++){const tx=await p.innerText('body'); none=tx.includes('一致する広告はありません'); const r=parse(tx); if(r.length>=ads.length) ads=r; if(none) break; await p.evaluate(()=>window.scrollTo(0,document.body.scrollHeight)); await p.waitForTimeout(2500);}
      }catch(e){err=e.message.split('\n')[0];}
      await p.close();
      out[t.no].queries[q]={count:ads.length,none,err,ads};
      console.log(t.no,q,ads.length,none?'(なし)':'',err);
      fs.writeFileSync(outf,JSON.stringify(out,null,1));
    }
  }
  await b.close();
})();
