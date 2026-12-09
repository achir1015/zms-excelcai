# 資料助秘Excel學習CAI

從零開始學 Excel 的 CAI（電腦輔助教學）系統。從開機、啟動 Excel、輸入資料開始，一路學到公式與函數（SUM、IF、VLOOKUP、SUMIFS…）、格式、排序篩選、樞紐分析、圖表、列印、保護與巨集，共 **8 篇**。

每一課的流程：
1. 先講解。
2. 看**示範動畫**。
3. 到系統內建的**虛擬 Excel** 上親手操作。

按錯時（例如公式忘了打 `=`、函數打錯出現 `#NAME?`、範圍選錯、複製公式忘了 `$`、輸入到錯的儲存格），「AI CAI 助秘」會馬上說明錯在哪裡。助秘**只給提示，不替學員操作，也不直接給完整公式**。不限時間，**沒通過不能往下一課**。

開發：吳玉柱 先生 與 Claude AI Opus 5.5

## 功能

- **虛擬 Excel 練習平台**：畫面全部自行繪製，完全不會動到真正的電腦或 Office，包括：
  - 電腦開關機（桌機主機＋螢幕、筆電）、桌面、開始功能表
  - Excel 開始畫面與範本、功能區八個索引標籤、名稱方塊、資料編輯列
  - 儲存格編輯、填滿控點、右鍵選單、對話框、工作表索引標籤
  - 公式計算引擎（約 60 個函數）
  - 排序、篩選、小計、樞紐分析表、圖表、條件式格式、資料驗證
  - 列印與 PDF、保護工作表、錄製與執行巨集
- **上課三階段**：
  1. 講解：旁邊的虛擬 Excel 用紅框指出要按的地方，配真人語音。看不懂可以請助秘換個方式講。
  2. 示範動畫：紅色游標自己在虛擬 Excel 上點選、打字、拖曳，每一步都有字幕＋真人語音說明，可以調速度。
  3. 實作測驗：Excel MCP 佈置練習活頁簿，學員親手操作，最後 2 題觀念選擇題全對才通過。
- **按錯立即提示**，系統會分析錯誤種類並針對性說明：
  - 公式錯誤：少了等號、直接打答案沒用公式、函數用錯（附函數語法）、各種錯誤值、範圍錯、少了絕對參照
  - 操作錯誤：選取範圍不對就按格式、排序欄位或方向錯、圖表類型錯、存檔類型錯（巨集會遺失）

  「給我提示」由淺入深分三層：要做什麼 → 位置 → 紅框指出。
- **出題有變化**：每課有多個題目範本，搭配不同的虛擬資料、儲存格與門檻值，優先出還沒做過的變化。也可以請 AI 換新資料出題：題目會先在看不見的虛擬 Excel 上自動試做通過，才交給學員。答案由系統依資料自動計算。
- **AI CAI 助秘**：使用學員自己的 Claude API 金鑰。沒設金鑰也有內建提示。
- **學習紀錄**：
  - 每次上課的日期、時間、每一步、操作與公式錯誤、提示、發問、測驗結果、暫停，以及進度百分比
  - 老師可以看全班
- **暫停與暫時下課**：計時會暫停。虛擬 Excel 當時的活頁簿、做到第幾步、對話都會存起來，下次從同一個地方繼續。
- **虛擬練習場**：多種內建虛擬範例資料（業務業績表、家庭收支表、成績單…）可以自由練習。
- **MCP 伺服器**：執行 `ZMSExcelCAI.exe --mcp --user 帳號`，就能讓 Claude Desktop／Claude Code 當家教，提供講解、出題、查錯誤、提示、函數說明、觀念題。
- **語音動態教學**：真人聲音（IndexTTS 照真人錄音樣本產生）配合聚光框，一步一步介紹系統。
- **單一公司帳號權限**：MariaDB 資料庫，提供老師、學員、訪客等角色。
- **虛擬範例**：一鍵建立範例老師、學員帳號與上課紀錄。

## 平台

| 平台 | 說明 |
|---|---|
| Windows 11 | 安裝檔 `ZMSExcelCAI-Setup-<版本>.exe`，內建 MariaDB（埠 3798）、帳號權限、程式內更新 |
| 線上版 | 同一份網頁放在 GitHub Pages，資料存在瀏覽器 |
| macOS | `.dmg` |
| iPhone／iPad | 線上安裝頁 |
| Android | `.apk` |

## 開發

```powershell
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python main.py              # 電腦版
.venv\Scripts\python main.py --web 8790   # 只開伺服器，瀏覽器開 http://127.0.0.1:8790/?k=dev
.venv\Scripts\python tools\build_course.py    # 產生課程資料 assets/course
.venv\Scripts\python tools\check_course.py    # 檢查課程結構
node tests\run_verify.js                      # 每一種題目變化都在虛擬 Excel 上自動做一遍
.venv\Scripts\python tools\build_windows.py   # 產生安裝檔
```

- 虛擬 Excel 的程式都在 `js/excel/`：

  | 檔案 | 內容 |
  |---|---|
  | `calc.js` | 公式引擎 |
  | `model.js` | 活頁簿資料 |
  | `core.js` | 畫面 |
  | `act.js` | 操作 |
  | `input.js` | 滑鼠鍵盤 |
  | `check.js` | 狀態判斷與示範動畫 |
  | `task.js` | 題目步驟與錯誤分析 |

  單獨測試頁是 `tests/sim.html`。
- 課程內容寫在 `tools/course/part_a.py … part_h.py`，格式說明見 `docs/課程格式.md`。
- 圖示：`tools/make_icon.py`。
- 真人語音：`tools/make_voice.py`。Hugging Face 權杖放在 `data/hf_token.txt`，不會進 git。
- `packaging/mariadb` 不進 git，要從其他資料助秘系統複製。

## 課程來源

課程主題參考《Excel 入門到完整學習》的章節安排，以及 YouTube 的 Excel 教學影片播放清單。講解、示範、題目與範例資料全部為本系統原創撰寫，未收錄書籍內容。
虛擬 Excel 是本系統自行繪製的模擬畫面，不是微軟的軟體。Excel、Microsoft 365 等名稱為微軟公司的商標。

## 授權

- 程式：GPL-3.0
- 思源黑體 Noto Sans TC（OFL）
