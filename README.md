# 報價毛利分析工具

民電業務部報價毛利明細 → 自動產出「銷售平均表 / 線種整理 / 各線種細項」。

## 功能
- 上傳每月原始檔(`115XX報價毛利-1.xlsx`)自動清整:取「自製」「其它」、只留經銷長約/專案、刪除營業額 ≤ 0、加年月;可多選並與總表合併
- 本機執行時自動記住上傳過的月份,之後每月只需上傳當月原始檔;每年重新統計(雲端部署時停用)
- 也可上傳整理好的明細 Excel(檔名、分頁名稱不限;依欄位名稱自動找明細分頁)
- 依 `data/料號對照表.csv` 以**成品料號**覆寫 產品群、產品群細項、線徑,品名統一為標準寫法
- 新料號依品名規則預填建議分類,確認後寫回對照表(大家都能改,每次修改都是一個 git commit)
- 排除產品群「其它」;長約折讓率可調(預設 10%,只扣長約)
- 產出 Excel:比率欄為公式,可追溯;各線種細項可依層級收合

## 本機執行
```
pip install -r requirements.txt
streamlit run app.py
```
沒有 `.streamlit/secrets.toml` 時,對照表讀寫本機 `data/料號對照表.csv`。

## 部署(Streamlit Community Cloud)
1. 本 repo 建議設為 **Private**(Settings → General → Danger Zone → Change visibility)。
2. 建一個 Fine-grained personal access token:只授權這個 repo,權限 Contents = Read and write。
3. Streamlit Cloud 新增 App 指向 `app.py`,在 Settings → Secrets 貼上 `.streamlit/secrets.toml.example` 的內容並填入 token。
4. App 的分享設定改為只限受邀者(Only specific people can view this app),加入同仁 email。

## 檔案
| 檔案 | 說明 |
|---|---|
| `engine.py` | 讀檔、品名正規化、分類規則、彙總、產出 Excel(不依賴 Streamlit) |
| `raw_clean.py` | 每月原始檔清整、多月份合併、清整後總表輸出 |
| `history.py` | 記住已整理的月份(本機 `history/`,含敏感資料,不進 git) |
| `mapping_store.py` | 對照表讀寫(GitHub API 或本機檔) |
| `app.py` | Streamlit 介面 |
| `data/料號對照表.csv` | 成品料號 → 品名 / 線徑 / 芯數 / 產品群 / 產品群細項 |
