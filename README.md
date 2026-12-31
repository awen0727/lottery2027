# 活動抽獎平台 V2027（網頁）

GitHub Pages 上的網頁：管理後台 `admin.html`、現場控制台 `console.html`、舞台 `stage.html`、查榜 `board.html`、LINE 登記 `line.html`。
後端是 Google Apps Script，網址設定在 `config.js`。

## PowerPoint 增益集

- `ppt/index.html`：PowerPoint 內容增益集載入的頁面。選一次活動後，活動代碼會存在簡報檔裡，之後直接顯示 `stage.html`。
- `ppt/lottery-ppt-addin.zip`：給使用者下載的安裝包，內容就是 `ppt/install/`。修改 `ppt/install/` 後要重新壓縮。
- `安裝.bat` 只寫入目前使用者的 `HKCU\Software\Microsoft\Office\16.0\Wef\Developer`，不需要系統管理員權限。這是微軟提供給開發測試用的安裝方式，每台電腦都要各裝一次。
- `ppt/pack.html`：製作播放包。選活動、放入簡報後，在瀏覽器裡插入抽獎頁，並下載含一鍵啟動檔（`ppt/pack/*.bat`）的 zip。給不熟電腦的人用這個，不用另外安裝。
