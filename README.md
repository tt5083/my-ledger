# 我的記帳

個人記帳網頁。資料只存在使用者裝置的瀏覽器 localStorage，不上傳到 GitHub 或任何後端。

## 放上 GitHub Pages

1. 在 GitHub 建立一個新的 repository（例如 `my-ledger`）。
2. 把本資料夾的 `index.html` 上傳到 repository 根目錄（檔名必須是 `index.html`）。
3. 到 repository 的 Settings > Pages，Source 選 `Deploy from a branch`，Branch 選 `main` / `(root)`，儲存。
4. 等 GitHub 顯示網站網址後，用手機瀏覽器打開，再加入主畫面。

## 注意

- GitHub Pages 網站本身是公開的，任何人有網址都能打開這個記帳介面；但你的記帳資料只存在你自己的瀏覽器裡，不會跟著網頁公開。
- 手機和電腦的資料不會互通。
- 清除瀏覽器網站資料、換手機或換瀏覽器，資料不會自動跟過去。請定期用頁面裡的 JSON 備份匯出保存。
- 不要把匯出的 JSON 備份或 CSV 上傳到公開 repository。
