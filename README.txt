EMS-AI-Forms V0.1｜部署說明

1. 在 GitHub Desktop 點「Show in Explorer」。
2. 將本資料夾內的全部內容複製到 EMS-AI-Forms 專案資料夾根目錄。
3. 回到 GitHub Desktop，Summary 輸入：建立水量測定 V0.1
4. 按 Commit to main，再按 Push origin。
5. GitHub 網頁：Settings → Pages → Deploy from a branch → main / root → Save。
6. 網址：https://slow70429-tech.github.io/EMS-AI-Forms/

目前 V0.1 已完成：
- 內建公版 xlsm，不必每次上傳 Excel
- 手機拍照／照片預覽
- 選擇 w1～w24 工作表
- 基本資料與 40 筆量測資料確認
- 寫入公版並輸出 xlsm
- 保留既有公式與 VBA 資料

重要：
- 第一次開啟網頁時需要網路載入 SheetJS Excel 元件。
- AI 手寫辨識尚未在此版啟用；此版先驗證「公版、欄位對應、公式與輸出」流程。
- 開啟下載的 Excel 後，Excel 會重新計算平均流速與流量。
