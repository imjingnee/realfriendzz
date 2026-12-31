# 我們怎麼看彼此

兩人線上或線下同玩的互動測驗：自評、互猜答案，揭曉相處落差與摩擦地圖，再抽對話卡深聊。

## 目前狀態

- `index.html`：遊戲本體。兩人即時同步用 Firebase（專案 `realfriendzz`，和邀請卡同一個），玩完的結果、回饋與反應另外送到後台試算表。規則見 `firestore.rules`（需在 Firebase 主控台發布才生效）。
- `admin/`：後台，新增「遊戲場次」分頁（上方有「生日」清單，列出未來 30 天生日；看每場結果、篩選同意展出、下載 CSV、刪除）。
- `vendor/astronomy.browser.min.js`：算星位用（astronomy-engine，MIT 授權），只輸入年月日，不收出生時間。
- `backend/Code.gs`：收遊戲結果的功能（`saveGame`、`gameExtra`）和後台讀取；玩家勾選同意才會送來的生日（`saveBirthday`，存在試算表「生日」分頁，只有後台看得到，不進 CSV）。更新後要執行一次 `setup`，並用「新版本」重新部署。
- `result-preview.html`：結果頁案例預覽（虛構資料，可直接瀏覽）。
- `questions.v1.json`：原始題庫（五大人格白話版）。
- `questions.v2.json`：日常相處摩擦版題庫（5 軸、6 題摩擦情境、5 個形容詞）。

## 玩法

1. 選擇線上玩（不同時間地點）或線下玩（同一空間）。
2. 自我介紹 → 心理測驗 → 猜猜看 → 我們的關係。
3. 揭曉：默契分數、面向對照、摩擦地圖、形容詞三區、對話卡。

## 規劃

- 題庫目前寫在 `index.html` 裡；之後可改為讀取根目錄的 `questions.*.json`。

## 隱私

玩家的回答屬於個人資料，**不要上傳到本 repo**（`.gitignore` 已排除 CSV 與匯出檔）。
