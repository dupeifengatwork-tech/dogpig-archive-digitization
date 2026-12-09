# Checkpoint：黑邊裁切轉向.html（2026-12-09）

## 背景
在新電腦用 Chrome 開啟「黑邊裁切轉向.html」（掃描檔黑邊裁切＋轉向＋合成，單一離線 HTML，靠 File System Access API 直接讀寫資料夾）。

## 已解決：選完資料夾停在「尚未選擇」
- 現象：按「選擇資料夾」、選好後畫面沒變，也沒有錯誤訊息。
- 原因：Chrome 對 `file:///` 的「編輯檔案」權限是封鎖狀態，所以 `showDirectoryPicker({mode:"readwrite"})` 不詢問就丟出 AbortError，原程式把 AbortError 當成使用者取消，直接靜默忽略。舊電腦會跳授權視窗，這台不會。
- 處理：使用者已解除封鎖（chrome://settings/content/fileSystemWrite），授權視窗會正常跳出，原版可以用了。
- 另外做了一個備用版（repo 分支 `claude/adoring-mendel-b0akf7` 的 `黑邊裁切轉向.html`）：新增「相容模式選資料夾」，改用 `<input webkitdirectory>` 讀取，寫入結果在記憶體裡打包成 ZIP 下載（含紀錄 CSV、`_to_delete` 備份，以及要刪除的檔案清單 txt）。已用模擬資料測過整個流程。權限正常的電腦用不到這個版本。

## 目前卡住：合成時出現「只能合成同一件的檔案」
- 現象：點選 `YJC_17_063-001.tif` 後再點 `YJC_17_063-002.tif`，跳出「只能合成同一件的檔案（目前是 YJC_17_063-001）」。
- 原因（已驗證）：工具用 `NAME_RE2 = /^(.+)_(\d+)\.tiff?$/i` 把檔名拆成「件名＿頁碼」，規定頁碼前要用**底線**。這批檔案的頁碼前是**連字號**（`063-001`），比對失敗後，程式把整個檔名當成件名，所以每一頁都被當成不同件，無法合成。
  - `YJC_17_063-001.tif` → 不符合，件名變成 `YJC_17_063-001`
  - `YJC_17_063_001.tif` → 件名 `YJC_17_063`、頁碼 `001`（正常）
- 受影響的範圍：同一個 regex 也用在 `itemKey`、`itemNumber`、`pageInfo`，連帶影響進度總覽的件號分組、「件號範圍」登記、合成後的自動補號（`renumberPlan`），以及 PDF 過期提示。

## 下一步（待決定）
1. 確認檔名規則：連字號是這一批的例外，還是之後都會這樣命名？
2. 二選一：
   - A. 修改工具，讓 regex 同時接受 `_` 和 `-`，例如 `/^(.+)[_-](\d+)\.tiff?$/i`。補號產生新檔名時要沿用原本的分隔符號（目前 `renumberPlan` 和 `pageInfo` 寫死用 `_`，要一起改），並且要測試合成、補號、進度總覽、件號範圍這幾個功能。
   - B. 不改工具，先把檔名批次改成底線格式（但要注意 SPEC 的命名規則和其他階段的工具是否一致）。
3. 卡片上的「看起來已修過」標示，與這個問題無關（兩張圖都沒有偵測到黑邊）。

## 相關檔案
- 原版：使用者電腦上的 `黑邊裁切轉向.html`（約 2685 行，regex 在 `<script>` 介面段開頭 `NAME_RE2`，合成限制在 `togglePick`）
- 相容模式版：GitHub `dupeifengatwork-tech/dogpig-archive-digitization`，分支 `claude/adoring-mendel-b0akf7`
