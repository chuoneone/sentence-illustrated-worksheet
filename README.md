# 逐句圖文學習單 Skill（`sentence-illustrated-worksheet`）

把古文或現代課文做成「**一句配一張圖**」的 A4 Word 學習單（`.docx`），支援 **Claude Code**、**Codex CLI** 與 **Antigravity**。

核心採用「**6～8 格多格連環大圖＋Python 自動裁切**」省額度生圖法：一次生成 6 格（`2×3`）或 8 格（`2×4`）無文字拼貼大圖，再自動去白邊裁成獨立單圖嵌入學習單——像 16 句的《愛蓮說》**只需生 2 張圖**（省下約 87.5% 生圖額度），畫風與角色也更統一。

---

## 功能亮點

- **省額度 6～8 格自動裁切（`scripts/slice_grid.py`）**：自動依左至右、上至下切分網格大圖，並修剪殘留純白隔線（同時保護米白宣紙底色），統一輸出 `1152×864` 4:3 PNG。
- **100% 忠於原文**：不擅自刪改課文；遇到長句會先列出編號清單詢問要「逐分句細拆」或「維持完整原句」。
- **圖內嚴格無文字**：避免 AI 繪圖產生中文字亂碼；所有原文、白話翻譯與關鍵詞皆由 Word 精準排版。
- **開箱即用 Word 學習單（`scripts/build_worksheet.py`）**：
  - A4 直式、全份統一字型（預設標楷體 `DFKai-SB`，支援 `--font` 自訂）
  - 左圖右文 2 欄表格，每列鎖定 `<w:cantSplit/>` 防止單句圖文跨頁被切斷
  - 內建資源班友善「課文小挑戰」頁（勾選比較表、選擇題、書寫題）與獨立「教師參考解答」頁

---

## 安裝方式

### 1. 安裝 Python 相依套件

```bash
pip install -r requirements.txt
```

### 2. 安裝到你的 AI 工具（可直接複製指令）

#### Claude Code
- **macOS / Linux / Git Bash**：
  ```bash
  git clone https://github.com/chuoneone/sentence-illustrated-worksheet.git ~/.claude/skills/sentence-illustrated-worksheet
  ```
- **Windows PowerShell**：
  ```powershell
  git clone https://github.com/chuoneone/sentence-illustrated-worksheet.git "$HOME\.claude\skills\sentence-illustrated-worksheet"
  ```

#### Codex CLI
- **macOS / Linux / Git Bash**：
  ```bash
  git clone https://github.com/chuoneone/sentence-illustrated-worksheet.git ~/.codex/skills/sentence-illustrated-worksheet
  ```
- **Windows PowerShell**：
  ```powershell
  git clone https://github.com/chuoneone/sentence-illustrated-worksheet.git "$HOME\.codex\skills\sentence-illustrated-worksheet"
  ```

#### Antigravity
- **macOS / Linux / Git Bash**：
  ```bash
  git clone https://github.com/chuoneone/sentence-illustrated-worksheet.git ~/.gemini/config/skills/sentence-illustrated-worksheet
  ```
- **Windows PowerShell**：
  ```powershell
  git clone https://github.com/chuoneone/sentence-illustrated-worksheet.git "$HOME\.gemini\config\skills\sentence-illustrated-worksheet"
  ```

---

## 使用方式

安裝好後，直接在 Claude Code、Codex CLI 或 Antigravity 對話框貼上課文或篇名：

- 「幫我做《愛蓮說》的逐句圖文學習單，一句配一張圖，一次生 8 格裁切」
- 「把下面這篇課文做成逐句圖文學習單（附白話跟閱讀測驗）」

### 單獨執行腳本（進階）

1. **裁切 2×4 八格大圖**：
   ```bash
   python scripts/slice_grid.py --input grid1.png --out-dir ./images --rows 2 --cols 4 --start-index 1 --count 8
   ```
2. **用範例資料產出並驗證 Word 學習單**（需先備妥 `images/01.png`～`16.png`）：
   ```bash
   python scripts/build_worksheet.py --data examples/ailianshuo_sample.json --img-dir ./images --out 愛蓮說_逐句圖文學習單.docx --verify
   ```

---

## 檔案結構

```text
sentence-illustrated-worksheet/
├── SKILL.md                        # AI Skill 核心指令與多格生圖規範
├── README.md                       # 安裝與使用說明
├── LICENSE                         # MIT License
├── requirements.txt                # Python 相依套件 (python-docx, Pillow)
├── scripts/
│   ├── slice_grid.py               # 6~8 格大圖自動去白邊裁切工具
│   └── build_worksheet.py          # Word 學習單 (.docx) 生成與驗證工具
└── examples/
    └── ailianshuo_sample.json      # 《愛蓮說》16 句完整 JSON 範例
```
