# Excel 資料工作室（GRID / OPS）

以 macOS 使用者為主的 Excel 學習網站：22 課從快捷鍵一路學到 Power Query、VBA，幾乎每課都附練習檔，並有 AI 學習教練與中文語音朗讀。

**線上網址：** https://excel.coachxue.com

## 畫面截圖

| 首頁 | 課程頁 | AI 學習教練 |
| :-: | :-: | :-: |
| <img src="docs/screenshots/01-home.webp" alt="Excel 資料工作室首頁" width="260"> | <img src="docs/screenshots/02-lesson.webp" alt="Excel 資料工作室課程頁" width="260"> | <img src="docs/screenshots/03-ai-coach.webp" alt="Excel 資料工作室AI 學習教練" width="260"> |

## 課程地圖（5 個階段、22 課）

- **P1 基礎：** macOS 快捷鍵、基礎函式、條件判斷
- **P2 統計與查找：** 條件統計、查找比對、樞紐分析表、條件式格式化
- **P3 資料整理與呈現：** 資料驗證、文字與日期函式、圖表設計、命名範圍與表格、保護與安全
- **P4 進階分析：** 陣列與動態函式、進階函式、假設分析、Power Query、Power Pivot 與資料模型
- **P5 自動化：** VBA 基礎、VBA 進階、VBA 實戰專案、綜合挑戰、WPS JS 宏

## 主要功能

- **練習檔下載：** 22 課中有 21 課附 CSV 練習資料，部分課程提供完整練習包。
- **操作示範：** 樞紐分析、條件式格式化、資料驗證、圖表、Power Query、資料模型等課有示範影片。
- **平台差異提示：** 遇到 macOS 版 Excel 或 WPS 的功能差異會特別標出；有 Mac 鍵盤快捷鍵視覺化元件。
- **速查與測驗：** 函式與 VBA 速查手冊、課內速查抽屜、測驗、全站搜尋。
- **AI 學習教練與語音朗讀：** 針對課程內容回答問題，可用台灣中文語音朗讀回覆。
- **圖解：** 決策流程圖用 Mermaid 產生，分明暗兩種版本。

## 使用技術

- **前端：** HTML、CSS、JavaScript（ES modules，課程資料按課分檔載入）
- **後端：** Vercel Serverless Functions（Node.js：/api/chat、/api/tts、/api/voices、/api/health）
- **AI：** Groq 免費方案（主模型 openai/gpt-oss-120b，失敗時改用 gpt-oss-20b）
- **語音：** Azure Speech
- **內容與素材工具：** Python 腳本（產生課程資料、示範影片與頁面 meta）、Mermaid
- **部署：** Vercel（推上 GitHub 後自動部署）

## 資訊安全設計

- 所有金鑰只放在後端環境變數，前端程式不含任何金鑰。
- 每個 IP 每分鐘的請求上限與 CORS 白名單。
- 模型和回覆長度由後端決定，不接受前端指定；沒有設定金鑰時，AI 教練會顯示暫停服務。

## 我負責的部分

個人獨立專案，搭配 AI 程式助理開發：依自己在工作上大量使用 Excel 的經驗規劃 22 課內容與練習資料、網站開發、AI 教練與語音功能串接、部署與維運。

## 本機執行

這個專案沒有獨立的 Node 伺服器，AI 教練與語音走 Vercel Serverless Functions。要在本機完整測試，可安裝 Vercel CLI 後執行 vercel dev，並在本機設定 GROQ_API_KEY、AZURE_KEY、AZURE_REGION。只看課程頁面的話，用任何靜態網頁伺服器開啟資料夾即可。
