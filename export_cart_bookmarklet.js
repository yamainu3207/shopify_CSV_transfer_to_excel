// Shopifyカート → CSV ダウンロード ブックマークレット
// 動作: クリックで /cart.js を取得し、既定のダウンロードフォルダへ cart.csv を保存します。
// 使い方: Chromeでブックマーク新規作成 → URL欄に「=== 1行版 ===」を貼付(先頭 javascript: が消えたら手入力)。
//   対象のShopifyストアにログイン済みの状態で、カートページを開いてからクリック。「DL ○点 ¥○」で成功。
//   保存後は run_transfer.bat が「ダウンロード\cart.csv」を日付フォルダへ移動して転記します(移動によりDL原本は削除)。
// 注意: https必須。Shopifyの /cart.js を使用。金額は最小単位(×100)で保持されるため /100 で通貨単位に換算。

// === 読みやすい版(参考) ===
(async () => {
  try {
    const c = await (await fetch('/cart.js', { headers: { Accept: 'application/json' } })).json();
    const y = n => Math.round(n / 100);           // Shopifyは金額を最小単位(×100)で保持
    const e = s => '"' + String(s == null ? '' : s).replace(/"/g, '""') + '"';
    const H = ['商品名', 'バリエーション', 'SKU', '数量', '単価(円)', '小計(円)', '商品URL'];
    const R = c.items.map(i => [i.product_title, i.variant_title || '', i.sku || '', i.quantity, y(i.price), y(i.line_price), location.origin + i.url.split('?')[0]].map(e).join(','));
    const T = ['合計', '', '', '', '', y(c.total_price), ''].map(e).join(',');
    const csv = '﻿' + [H.map(e).join(','), ...R, T].join('\r\n');  // BOM付きUTF-8(Excel文字化け対策)
    const b = new Blob([csv], { type: 'text/csv' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(b); a.download = 'cart.csv';           // 既定のダウンロードフォルダへ保存
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    alert('DL ' + c.item_count + '点 ¥' + y(c.total_price) + ' → cart.csv');
  } catch (x) { alert('エラー: ' + x.message); console.error(x); }
})();

/* === 1行版(ブックマークのURL欄にこの行だけを貼る) ===

javascript:void((async()=>{try{const c=await(await fetch('/cart.js',{headers:{Accept:'application/json'}})).json();const y=n=>Math.round(n/100),e=s=>'"'+String(s==null?'':s).replace(/"/g,'""')+'"';const H=['商品名','バリエーション','SKU','数量','単価(円)','小計(円)','商品URL'];const R=c.items.map(i=>[i.product_title,i.variant_title||'',i.sku||'',i.quantity,y(i.price),y(i.line_price),location.origin+i.url.split('?')[0]].map(e).join(','));const T=['合計','','','','',y(c.total_price),''].map(e).join(',');const csv='﻿'+[H.map(e).join(','),...R,T].join('\r\n');const b=new Blob([csv],{type:'text/csv'}),a=document.createElement('a');a.href=URL.createObjectURL(b);a.download='cart.csv';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),1000);alert('DL '+c.item_count+'点 ¥'+y(c.total_price)+' → cart.csv')}catch(x){alert('エラー: '+x.message);console.error(x)}})());

*/
