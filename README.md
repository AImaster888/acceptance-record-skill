# acceptance-record：公共工程驗收／初驗紀錄 AI 助手（Claude Skill）

版本：**v0.5（2026-12-12）**

驗收時邊看邊用講的，AI 只記錄；講完說「驗收結束」（或「初驗結束」），AI 整理成驗收經過、不符情形、改善期限、備註，每條並列「原話」和書面寫法給你確認；說「定案」才套工程會〈驗收紀錄〉或〈初驗紀錄〉格式，輸出一份 Word。

電腦（Claude Code）和手機／網頁（claude.ai）都能用。

## 說明影片

- 驗收紀錄邊驗邊講｜講完說「定案」，就輸出驗收紀錄（含安裝）：https://youtube.com/shorts/7lGzIe_DmAY

## 三句話就會用

| 你說 | AI 做什麼 |
|---|---|
| 「驗收紀錄」或「初驗紀錄」＋開始口述 | 只記錄，回「已記下」。講錯重講、重複、閒聊都沒關係，照單全收 |
| 「驗收結束」／「初驗結束」 | 一次問完缺的基本資料（機關、年月日、案號、廠商…，**不講就空白**）；有缺失一定問**改善期限**（全部缺失一次改善、一個期限），不自己訂天數，再把口述切條分成四段，每條並列「原話」與書面寫法，列出建議刪除（講錯、重複、閒聊）和請你確認的地方 |
| 「定案」 | 套工程會格式輸出 Word；另存一份「原話對照」，事後查得到當時怎麼講 |

**三條紅線**：不加沒講的事實（數量、期限、年份）、不改程度與範圍（「好幾片」「很輕微」照原話）、不改對象。沒講改善期限，AI 會問你，不會自己訂。

## 範例（全部虛構）

`docs/example/`：○○車站月台雨棚及排水改善工程的驗收口述 → 整理報告 → 定案 JSON → [輸出的 Word](docs/example/acceptance-record-example.docx)（[預覽圖](docs/example/acceptance-record-example.png)）＋原話對照。

## 安裝

### 電腦：Claude Code

最簡單：直接跟 Claude Code 說「幫我從 https://github.com/AImaster888/acceptance-record-skill 安裝技能」。

或手動把 `acceptance-record` 資料夾整個複製到：

- Windows：`%USERPROFILE%\.claude\skills\`
- macOS／Linux：`~/.claude/skills/`

需要 Python 3 和 python-docx（`pip install python-docx`）。

### 手機／網頁：claude.ai

1. 到本頁右側 **Releases** 下載最新版的 `acceptance-record-skill-v版號.zip`（不要用綠色 Code 按鈕的「Download ZIP」，那個多包一層資料夾，上傳會失敗）
2. claude.ai →「設定」→「功能」，開啟程式碼執行與檔案建立，並在「技能」上傳這個 zip
3. 手機 Claude App 用同一個帳號登入就能用，口述可以直接用語音輸入

## 內容

```
acceptance-record/
├─ SKILL.md                      技能說明（AI 讀這份）
├─ scripts/fill_acceptance.py    套版程式
├─ templates/em27.docx           驗收紀錄（工程會格式）
└─ templates/em26.docx           初驗紀錄（工程會格式）
```

## 資料來源

- 行政院公共工程委員會「政府採購 > 招標相關文件及表格」公開表單，頁面未標版次，2026-12-12 下載，原檔 .doc 轉 .docx，內容未改：
  - 驗收紀錄檔（em27）：https://www.pcc.gov.tw/content/list?eid=5318
  - 初驗紀錄（em26）：https://www.pcc.gov.tw/content/index?eid=5317&type=C
- 兩張表尾都註明「本紀錄所定格式僅供參考，使用機關得視實際需要自行調整」

## 注意

- AI 整理的書面寫法只是**建議**，正式簽認前請驗收人員確認；原話對照可供查證
- 簽名欄一律留白，給現場人員簽章
- 範本的勾選框原用 Monotype Sorts 字型，很多電腦沒裝會整個消失，程式改用 Wingdings
- 工程會表單換版時，程式會檢查標題與欄位，對不上就停下來，不會亂填

## 版本歷程

- **v0.5（2026-12-12）** 簽名區（含上下合併格）不跨頁、沒填的段落只留 2 行空白；有不符情形時，「驗收結束」後一定問改善期限：全部缺失一次改善、只問一個期限（主驗已講就照寫），不自己訂天數
- **v0.4（2026-12-12）** 公開版首版。三階段（收集 → 整理報告 → 定案出 Word）；支援驗收紀錄、初驗紀錄；機關、年月日都要問，有講才填、不講空白；程度詞照原話保留；程式擋重複欄位、空白項、日期時間格式錯誤、範本換版，不覆寫既有檔（加 `--overwrite` 才覆蓋）；內容多時簽名欄不會被拆到兩頁。經 Codex 出題實測與兩輪驗收
