# 寵物店商品效期管理

單一 index.html 網頁，網址：https://a74510662-prog.github.io/pet-expiry-manager/

- 狀態：181 天以上正常、91～180 天觀察名單、90 天內（含過期）待處理、手動下架後移入已下架
- 支援 PDA 掃描連續建檔、Excel 匯入商品主檔、匯出／還原備份
- 兩種資料模式：
  - **本機模式**（預設）：資料存在該裝置瀏覽器 localStorage
  - **雲端模式**：電腦與 PDA 透過 Google 試算表連動，設定方式見 [雲端設定步驟.md](雲端設定步驟.md)
- 資料存取集中在 index.html 的 `Store`（本機快取＋待上傳佇列）與 `RemoteAdapter`；雲端程式為 [apps-script.gs](apps-script.gs)
