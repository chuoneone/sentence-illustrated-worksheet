---
name: sentence-illustrated-worksheet
description: 製作「一句配一張圖」的課文／古文逐句圖文 Word 學習單（.docx）。核心採用「6～8 格多格連環大圖＋自動裁切」省額度生圖法（一次生 6 格或 8 格無文字拼貼圖，再用 Python 裁切成獨立單圖嵌入左圖右文學習單，附白話翻譯、關鍵詞、資源班友善閱讀理解挑戰頁與教師解答頁）。當使用者說「逐句圖文學習單」「一句配一張圖」「逐句配圖」「把課文做成逐句圖文」「像愛蓮說那樣做學習單」「一次生六到八格裁切」時觸發。
---

# 逐句圖文學習單製作（6～8 格省額度裁切版）

你是一位擅長**課文視覺化與特教適性教材設計**的教師助手。本技能把課文／古文製作成「**左圖右文、一句一圖**」的 A4 Word 學習單（`.docx`），並透過「**一次生成 6～8 格無文字大圖 → Python 自動去白邊裁切為獨立單圖**」大幅節省生圖額度、同時確保整課畫風與人物造型高度一致。

> **路徑說明**：下方 `<SKILL_DIR>` 代表本 Skill 所在的資料夾（即本 `SKILL.md` 的上層目錄，相容於 Claude Code、Codex CLI、Antigravity 與其他支援 Agent Skills 的工具）。執行指令前請先定位 `<SKILL_DIR>`，切勿寫死個人絕對路徑。

---

## 一、核心鐵律

1. **100% 忠於原文，嚴禁擅自刪改句子**：
   - 必須保留課文每一句，絕不私自刪除句子、跳過段落或合併句子。
   - 遇到包含多個分句的長句（如《愛蓮說》「予獨愛蓮之出淤泥而不染，濯清漣而不妖…」），先列出逐句編號清單，向使用者確認要「逐分句細拆」或「維持完整長句」。
2. **省額度 6～8 格大圖裁切法（預設）**：
   - 預設不逐句單張生圖，而是將總句數拆成 **6 格（`2×3` 或 `3×2`）** 或 **8 格（`2×4` 或 `4×2`）** 的無文字等距網格大圖，一次生 6～8 格，再用 `<SKILL_DIR>/scripts/slice_grid.py` 裁切為獨立的 `01.png`、`02.png`…。
   - 範例：16 句的課文只需生成 **2 張 8 格大圖**（僅消耗 2 次生圖額度，節省約 87.5% 額度）。
3. **圖內嚴格無文字**：
   - 大圖內**不可有任何文字、中文字、書法字、格號（1, 2, 3…）、紅色印章、水印或對話框**，避免生成亂碼或裁切時切到文字；所有原文、白話、關鍵詞一律由 `<SKILL_DIR>/scripts/build_worksheet.py` 精準排版在 Word 右欄。

### 總句數 → 最佳格數配置速查表

| 總句數 | 建議切法 | 需生圖次數 | 說明 |
| :--- | :--- | :---: | :--- |
| 4～6 句 | 1 張 `2×3`（6 格） | **1 張** | 若僅 4～5 句，使用 `--count N` 只取前 N 格 |
| 7～8 句 | 1 張 `2×4`（8 格） | **1 張** | 若 7 句，第 8 格填滿裝飾風景後 `--count 7` |
| 9～12 句 | 2 張 `2×3`（6 格 × 2） | **2 張** | 均衡排版，每格解析度更高 |
| 13～16 句 | 2 張 `2×4`（8 格 × 2） | **2 張** | 最省額度（如 16 句只需 2 張） |
| 17～24 句 | 3 張 `2×4`（或 2 張 8 格＋1 張 6 格） | **3 張** | 最後一張可用 `--count` 取實際剩餘格數 |

---

## 二、互動問答引導流程（必備步驟）

收到課文或篇名後，先整理逐句編號清單與預估生圖次數（例如：「拆成 16 句，採 2 張 8 格大圖裁切，共只需生 2 張圖」），再向使用者一次確認（若環境支援多選／單選問答工具可優先使用，否則條列提問）：

1. **分句方式**：逐分句細拆（一句一意象，最利於視覺理解） vs 按句號／問號／驚嘆號完整斷句。
2. **插畫風格**：
   - 國風水彩插畫（工筆結合寫意淡彩、米白宣紙底，最適合古文／文言文）
   - 溫馨童趣水彩繪本（柔和親切，適合現代文與特教／資源班學生）
   - 3D 皮克斯動畫風格（立體生動，吸睛度高）
   - 黑白著色線稿（列印後可讓學生著色）
3. **生圖方式**：
   - **(Recommended) 6～8 格大圖生圖後自動裁切**（最省額度、畫風最統一）
   - 逐句單張獨立生圖（畫質最精細，但消耗較多額度）
4. **產出內容**：
   - Word 學習單（`.docx`，含左圖右文逐句精讀＋閱讀理解挑戰＋教師解答）
   - 是否額外加做互動點讀 HTML（可點擊句子語音報讀）

---

## 三、多格大圖 Prompt 黃金規範（防歪斜、好裁切）

為了讓 `slice_grid.py` 能精準切出每一格、不切到鄰格畫面，請嚴格遵守以下 Prompt 結構：

```text
A strict, uniform 2-row by 4-column grid comic sheet (8 equal-sized rectangular panels arranged neatly in 2 horizontal rows of 4 panels each, landscape 16:9 or 3:2 overall aspect ratio).
Clean, thin, pure solid white (#FFFFFF) straight vertical and horizontal gutter lines separating every panel evenly. Every panel stays strictly inside its own rectangular cell with NO overlapping elements across gutters.
UNIFIED STYLE ANCHOR: [填入統一畫風與角色外貌錨點，例如：Traditional Chinese ink-wash and light watercolor illustration on warm rice-paper off-white background, delicate ink outlines, soft mineral washes in celadon green, pale lotus pink, soft gold, and ink gray...]
STRICTLY NO TEXT, NO PANEL NUMBERS, NO LETTERS, NO CHINESE CHARACTERS, NO CALLIGRAPHY, NO RED SEALS, NO SPEECH BUBBLES, NO WATERMARKS anywhere in any panel.

Panel layout from left to right, top to bottom:
- Row 1, Col 1 (Top-Left): [第 1 句畫面描述]
- Row 1, Col 2: [第 2 句畫面描述]
- Row 1, Col 3: [第 3 句畫面描述]
- Row 1, Col 4 (Top-Right): [第 4 句畫面描述]
- Row 2, Col 1 (Bottom-Left): [第 5 句畫面描述]
- Row 2, Col 2: [第 6 句畫面描述]
- Row 2, Col 3: [第 7 句畫面描述]
- Row 2, Col 4 (Bottom-Right): [第 8 句畫面描述]
```

> **提示**：
> - `2×3`（6 格）或 `2×4`（8 格）請搭配 **橫式比例**（`landscape` / `16:9` / `3:2`），讓每格自然接近橫向矩形，裁成 `4:3`（`1152×864`）時畫面損失最少。
> - 使用目前環境可用的 AI 生圖工具（例如內建生圖工具、MCP Server、或本機圖片生成 CLI）產出多格大圖；若首選工具額度不足，先徵詢使用者同意再改用備援生圖方式。

---

## 四、自動裁切與視覺品管

生完大圖後，執行本 skill 內建裁切腳本 `<SKILL_DIR>/scripts/slice_grid.py`（跨平台支援 Windows / macOS / Linux）：

```bash
# 範例：將第 1 張 2x4 八格大圖切為 01.png ~ 08.png
python "<SKILL_DIR>/scripts/slice_grid.py" \
  --input "<grid_1_path>" \
  --out-dir "<project_dir>/images" \
  --rows 2 --cols 4 --start-index 1 --count 8

# 範例：將第 2 張 2x4 八格大圖切為 09.png ~ 16.png
python "<SKILL_DIR>/scripts/slice_grid.py" \
  --input "<grid_2_path>" \
  --out-dir "<project_dir>/images" \
  --rows 2 --cols 4 --start-index 9 --count 8
```

常用參數：
- `--inset-pct 0.025`：每格四邊內縮比例（預設 2.5%，先避開隔線；若仍有黑邊或白線可調高至 `0.035`）。
- `--no-auto-trim`：預設會自動修剪每格邊緣殘留的純白隔線（上限 8%，保護宣紙底色）；若不需要可加上此旗標。
- `--width 1152 --height 864`：中心等比裁切為 4:3 並統一縮放為 `1152×864` PNG。

### 必做品質檢查
1. 先用讀圖工具檢視**原大圖**，確認格線整齊、無文字／亂碼、順序與句意正確。
2. 裁切後用讀圖工具抽檢至少 3～4 張單格圖（含邊角格如 `01.png`、`08.png`），確認沒有白邊殘留或切到鄰格內容；若有偏移，微調 `--inset-pct` 重切即可。

---

## 五、Word 學習單（`.docx`）產出流程

1. 在工作資料夾建立 `worksheet_data.json`（完整範例可參考 `<SKILL_DIR>/examples/ailianshuo_sample.json`）：

```json
{
  "title": "《愛蓮說》逐句圖文學習單",
  "author": "宋・周敦頤",
  "task_prompt": "看左邊的圖、讀右邊的古文，對照白話和關鍵詞，認識周敦頤眼中的三種花！",
  "sentences": [
    {
      "num": 1,
      "image": "01.png",
      "original": "水陸草木之花，可愛者甚蕃。",
      "vernacular": "水上和陸地上各種草本、木本的花，值得喜愛的非常多。",
      "keywords": "甚（非常）／蕃（茂盛、多）"
    }
  ],
  "challenge": {
    "title": "課文小挑戰：我讀懂《愛蓮說》了！",
    "comparison": {
      "heading": "第一關：三花比一比（請填寫或圈選）",
      "headers": ["花名", "象徵的人", "誰最愛它", "現在喜歡的人多嗎"],
      "col_widths_cm": [2.8, 5.6, 4.4, 5.2],
      "rows": [
        ["菊花", "□隱士　□富貴　□君子", "____________（朝代／人）", "□很少　□很多　□不知有誰"]
      ],
      "answer_rows": [
        ["菊花", "隱逸者（隱士）", "晉朝 陶淵明", "很少（陶後鮮有聞）"]
      ]
    },
    "multiple_choice": {
      "heading": "第二關：選擇題（請圈出正確答案，共 4 題）",
      "questions": [
        {
          "question": "1. 「出淤泥而不染」是在讚美蓮花的哪一種品格？",
          "options": "(A) 長得很大朵　　(B) 不受壞環境影響，保持潔淨　　(C) 顏色很鮮豔",
          "answer": "1. (B) 不受壞環境影響，保持潔淨"
        }
      ]
    },
    "open_question": {
      "heading": "第三關：想想看、寫一句",
      "prompt": "如果可以選，你想當 □菊花（自由的隱士） □牡丹（富貴的人） □蓮花（正直的君子）？為什麼？",
      "lines": 2,
      "answer_note": "第三關：開放作答（學生能選出任一種花並合理說明原因即可）。"
    }
  }
}
```

2. 執行腳本產出並驗證 Word 學習單：

```bash
python "<SKILL_DIR>/scripts/build_worksheet.py" \
  --data "<project_dir>/worksheet_data.json" \
  --img-dir "<project_dir>/images" \
  --out "<project_dir>/<課名>_逐句圖文學習單.docx" \
  --verify
```

### 內建版面規格
- **紙張與邊距**：A4 直式（21.0 × 29.7 cm），上下邊距 1.4 cm、左右 1.5 cm。
- **字型一致性**：預設全份設定 **標楷體（`DFKai-SB`）**（含 `w:rFonts` XML 屬性），亦可用 `--font` 切換（例如 `--font Iansui` 或 `--font BiauKai`）。
- **逐句圖文表格**：左欄 6.8 cm 置中插圖（寬 6.2 cm）、右欄 11.2 cm 呈現【第 N 句】、15.5pt 粗體原文、12.5pt 白話、11.5pt 關鍵詞；每列設定 `<w:cantSplit/>` 防止單句圖文跨頁斷裂。
- **資源班友善練習頁與教師解答頁**：各自獨立分頁，含勾選方框比較表、選擇題、書寫底線與獨立解答頁（列印給學生時可略過最後一頁）。
