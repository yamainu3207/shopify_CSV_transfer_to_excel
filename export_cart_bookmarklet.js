// Shopifyカート → CSV 自動保存ブックマークレット
// 動作: クリックで /cart.js を取得し、選んだフォルダ内の <YYMMDD>\cart.csv へ直接書き込む。
// ポイント: showDirectoryPicker は「ユーザー操作直後」でないと動かないため、
//           await(fetch等)より前に呼ぶ必要がある。保存先は window 変数に保持。
//   → セッション中は初回だけフォルダ選択、以降ワンクリック。タブを閉じ/リロードで再選択1回。
// 使い方: Chromeでブックマーク新規作成 → URL欄に「=== 1行版 ===」を貼付(先頭 javascript: が消えたら手入力)。
//   対象のShopifyストアにログイン済みの状態で、カートページを開いてからクリック。
// 注意: Chrome/Edge専用(File System Access API)。https必須。Shopifyの /cart.js を使用。

// === 読みやすい版(参考) ===
(async () => {
  try {
    let dir = window.__cartDir;
    if (!dir) {                                   // ← awaitより前に呼ぶのが肝
      dir = await showDirectoryPicker({ mode: 'readwrite' });
      window.__cartDir = dir;
    }
    const c = await (await fetch('/cart.js', { headers: { Accept: 'application/json' } })).json();
    const y = n => Math.round(n / 100);           // Shopifyは金額を最小単位(×100)で保持
    const e = s => '"' + String(s == null ? '' : s).replace(/"/g, '""') + '"';
    const H = ['商品名', 'バリエーション', 'SKU', '数量', '単価(円)', '小計(円)', '商品URL'];
    const R = c.items.map(i => [i.product_title, i.variant_title || '', i.sku || '', i.quantity, y(i.price), y(i.line_price), location.origin + i.url.split('?')[0]].map(e).join(','));
    const T = ['合計', '', '', '', '', y(c.total_price), ''].map(e).join(',');
    const csv = '\uFEFF' + [H.map(e).join(','), ...R, T].join('\r\n');  // BOM付きUTF-8(Excel文字化け対策)
    const d = new Date(), p = n => String(n).padStart(2, '0');
    const ymd = p(d.getFullYear() % 100) + p(d.getMonth() + 1) + p(d.getDate());
    const sub = await dir.getDirectoryHandle(ymd, { create: true });
    const fh = await sub.getFileHandle('cart.csv', { create: true });
    const w = await fh.createWritable(); await w.write(csv); await w.close();
    alert('保存完了 ' + ymd + '\\cart.csv (' + c.item_count + '点 ¥' + y(c.total_price) + ')');
  } catch (x) { alert('エラー: ' + x.message); console.error(x); }
})();

/* === 1行版(ブックマークのURL欄にこの行だけを貼る) ===

javascript:void((async()=>{try{let dir=window.__cartDir;if(!dir){dir=await showDirectoryPicker({mode:'readwrite'});window.__cartDir=dir;}const c=await(await fetch('/cart.js',{headers:{Accept:'application/json'}})).json();const y=n=>Math.round(n/100),e=s=>'"'+String(s==null?'':s).replace(/"/g,'""')+'"';const H=['商品名','バリエーション','SKU','数量','単価(円)','小計(円)','商品URL'];const R=c.items.map(i=>[i.product_title,i.variant_title||'',i.sku||'',i.quantity,y(i.price),y(i.line_price),location.origin+i.url.split('?')[0]].map(e).join(','));const T=['合計','','','','',y(c.total_price),''].map(e).join(',');const csv='\uFEFF'+[H.map(e).join(','),...R,T].join('\r\n');const d=new Date(),p=n=>String(n).padStart(2,'0'),ymd=p(d.getFullYear()%100)+p(d.getMonth()+1)+p(d.getDate());const sub=await dir.getDirectoryHandle(ymd,{create:true}),fh=await sub.getFileHandle('cart.csv',{create:true}),w=await fh.createWritable();await w.write(csv);await w.close();alert('保存完了 '+ymd+'\\cart.csv ('+c.item_count+'点 ¥'+y(c.total_price)+')')}catch(x){alert('エラー: '+x.message);console.error(x)}})());

*/
