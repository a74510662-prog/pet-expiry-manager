# 寵物店商品效期管理

單一 index.html 網頁，資料存在各店電腦的瀏覽器 localStorage。

- 狀態：181 天以上正常、91～180 天觀察名單、90 天內（含過期）待處理、手動下架後移入已下架
- 支援 PDA 掃描連續建檔、Excel 匯入商品主檔、匯出／還原備份
- 資料存取集中在 index.html 的 `Store`／`LocalAdapter`，日後可換成 Google 試算表 adapter
