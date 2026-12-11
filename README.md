# 健康記錄機器人 Personal Health Check Record

在自己電腦上執行的健康紀錄程式。可以有多位成員（例如「我」和「太太」），每個人的資料都分開存放。資料只存在自己的電腦，不會上傳。

## 怎麼用

**推薦：安裝成桌面 App（MacBook、Windows PC 都可以）**
1. 用 Chrome 或 Edge 開 https://james-jj2.github.io/personal-health-check-record/
2. 按頁面上方的「安裝成桌面 App」（或網址列右邊的安裝圖示）
3. 之後從桌面／應用程式圖示開啟，沒有網路也能用，拍照辨識也可以用

**離線檔案版**：按 Code → Download ZIP，解壓縮後開啟 `健康記錄機器人.html`。注意：直接用檔案開啟時，瀏覽器不允許文字辨識，拍照匯入要用 App 版，或改用「貼上文字」。

## 功能

- **檢驗趨勢**：勾選項目或按分類快速選取，曲線依甲狀腺、血糖、血脂等分類分組顯示（V1.4.5 起「重點」頁已移除）
- **拍照／截圖匯入**：選健保快易通的截圖或報告照片（也可以在電腦上直接 Ctrl+V／⌘V 貼上截圖），自動辨識文字，逐列核對後才存入。辨識程式和繁中字庫都在 `lib/`，不連網
- **貼上文字**：手機在截圖上長按拷貝文字（iPhone 原況文字、Google 智慧鏡頭），貼上後自動整理
- **手動新增**：自費檢驗、居家量測都可以記
- **匯入健康存摺**：健保署健康存摺 XML 或本工具的統計 Excel，整理就醫、用藥、牙科、疫苗與影像、檢驗趨勢
- **匯出 Excel**、深色／淺色（右上角切換）
- **彩色版面（V1.1）**：分頁、功能按鈕、檢驗類別各有代表色；偏高／偏低／範圍內分類色塊（點一下就選取該類）、統計表小趨勢圖與最近日期、「↻ 重新整理資料」一次畫出全部曲線
- **使用者密碼**：開啟時要輸入密碼，右下角「⚙ 管理」可以變更密碼或立即鎖定。密碼只存在每台裝置自己的瀏覽器，這只是防止旁人在同一台裝置上看到資料的畫面鎖，不是伺服器等級的保護

## 資料存在哪裡、兩台電腦怎麼共用

- 預設存在這台電腦的瀏覽器裡
- 按「連結資料檔」建立 `健康記錄資料.json`，之後每次變更自動存檔（Chrome、Edge）。把它放在 iCloud Drive、Google 雲端硬碟或 OneDrive 的資料夾，另一台電腦按「連結資料檔 → 開啟現有資料檔」，兩台就共用同一份資料。兩台不要同時開著修改
- 不支援自動存檔的瀏覽器（Safari、Firefox）：用「下載備份」／「讀取備份」搬資料

## 檔案

- `index.html`、`健康記錄機器人.html`：主程式（內容相同，前者給線上網址和 App 用）
- `健康存摺統計工具.html`：舊的單檔統計工具已於 2026-11-25 **併入健康記錄機器人**，這個檔案現在只會自動導向機器人（最後一版為 V1.1.1，可從 git 歷史取回）
- `lib/`：Excel 元件（SheetJS）、文字辨識（tesseract.js）與繁中／英文字庫
- `manifest.webmanifest`、`sw.js`、`icons/`：安裝成 App 與離線使用
- `health_bank_to_excel.py`：把健康存摺 XML 轉成含公式的 Excel（`python health_bank_to_excel.py 健康存摺.xml 輸出.xlsx`，需安裝 openpyxl）

## 隱私

這個 repo 只有程式。**請不要把自己的健康存摺 XML、Excel、資料檔或備份放進這個 repo**（`.gitignore` 已排除 `.xml`、`.xlsx`、`.json`、`.ics`）。沒有資料時畫面顯示的是虛構的示範資料。

本工具只整理資料，不提供醫療判讀。拍照辨識可能認錯字或數字，存入前請核對；檢驗結果請與醫師討論。

## 兩人共享資料（V1.2，GitHub 私人 repo）

程式放在這個公開 repo；**資料另外存在您自己的私人（Private）repo**，外人看不到。

1. GitHub 右上角「+」→ New repository，名稱 `health-data-private`，選 **Private**。
2. Settings → Developer settings → Personal access tokens → **Fine-grained tokens** → Generate new token：Repository access 只選 `health-data-private`，Permissions 的 **Contents** 設為 **Read and write**。
3. 在機器人按「☁ GitHub 共享」，貼上金鑰，按「連線並同步」。另一個人的手機用同一個網址、同一把金鑰做一次即可。

- 每次新增、修改會自動上傳；打開 App 或切回畫面時會自動下載對方的更新。
- 兩人同時修改時會自動合併，新增的紀錄不會遺失（刪除的紀錄有可能被對方那份補回來）。
- GitHub 會保留每次存檔的歷史版本。手機遺失時，到 GitHub 刪除那把金鑰即可失效。
- **不要把資料檔放進這個公開 repo。**
