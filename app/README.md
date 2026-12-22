# MAWB Generator（CAINIAO / AGL）

把「航班計劃表 + HC HIN LISTING」的資料，直接畫在 `MAWBBASE_CNEE_Orange.pdf`
底圖上，產生 `157-69001925+001.pdf` 這種 MAWB PDF。
不需要 Excel、不需要 PDFtk、不受電腦印表機設定影響。

> 交接／未完成事項：見 [`NEXT_STEPS.md`](./NEXT_STEPS.md)

## 快速開始（本機）

```bash
cd app
npm install
npm run build          # 產生 dist/
npm start              # http://localhost:8080
```

開發模式（前端熱更新，API 代理到 8080）：

```bash
npm start              # 終端 A：API
npm run dev            # 終端 B：http://localhost:5173
```

## Docker（辦公室電腦 / NAS，建議）

```bash
cd app
docker compose up -d --build
# 同事瀏覽器開 http://<主機IP>:8080
```

資料（LOT、版本、PDF、底圖）全部放在 `app/data`，直接複製這個資料夾就是備份。

## 設定頁（打單模板）

右上角「⚙ 設定」→ 全頁設定（`#/settings`）：

- **模板**：`航空公司(prefix) × 簽發代理`，可設 IATA agent code、Account No（可空）、
  RA code／簽名、**簽名公司（空白＝不印）**、費用組合、TACT 費率覆寫、運費模式、計費重量、
  執行日期、幣別；可搜尋（`157` / `QR` / `AGL` / IATA code），也可複製模板快速新增航空公司。
- **航空公司**：prefix（一律 3 位，65 → 065）、2 碼代號（QR／5Y／KZ，手動維護）、名稱、地址、預設模板。
- **簽發代理**：**公司名**、城市、RA code、簽名人；MAWB 會印「公司名 / 城市」，
  IATA code／Account No／簽名公司在模板中按航空公司設定。若仍有模板使用，刪除時可
  選另一個代理批次重新指派後再刪除。
- **目的站 (短|中|長)**：3 字母代碼 → 全名＋**航程別（短／中／長）**；費率統一在「TACT 費率」。
- **TACT 費率 / 目的站（單一清單）**：每個目的站 **6 個等級**——`MIN`（最低收費，金額）、`N`、`45+`、
  `100+`、`300+`、`500+`（HKD/kg，100+／300+／500+ 可留空）。產生 MAWB 時依計費重量自動選級：
  落在哪一級就用該級費率，下一級「以該級最低重量計費」較便宜時改用該級（as weight，
  計費重量會印成該級重量），運費低於 MIN 時用 MIN（Rate class 印 M、Rate 欄印最低收費金額）；
  Rate class 自動印 `M`／`N`／`Q`，**只填 N** 時視為舊的單一費率（Rate class 用全域設定）。
- 清單同時顯示**已加入目的站**（全部列出）與**待補三字碼的匯入城市**（只列前 60 筆，用搜尋找）。
  目的站預設「**已鎖**」，按一下變「可修改」才可改**三字碼、國別、FULL NAME 與 6 個費率**
  （改三字碼會一併搬移費率與模板覆寫）；每列可「刪除」，上方可「新增目的站」。
  國別是 2 碼 ISO（例：`GB`、`US`）可留空，匯入時會一併帶入；狀態只記錄「已解鎖」的 PORT
  （`settings.json` 的 `rates.editable`）。把某列按回「已鎖」會**立即儲存**（等同右上角「儲存」），
  並把全部列上鎖；解除鎖定（已鎖 → 可修改）只在本機生效，編輯後再按「已鎖」或「儲存」才會寫入。
- **TACT PDF 匯入**：在同一清單上傳 TACT rate book PDF（HKG 出口，例如 `hongkong_worldwide.pdf`、
  `hongkong_n_america.pdf`），只取每個城市「沒有航空公司」的一般費率，城市名＋2 碼國別保留、
  **三字碼留空**；填上三字碼按 Enter 就成為正式目的站（費率一起寫入、該列留在清單內可繼續編輯）。
  753 個城市已預先匯入；未用到的可逐筆刪除或「清除全部待補」。
- **航司燃油價格**：Airline / Effective Date / Short / Medium / Long（可新增、修改、儲存）；
  每列有「**已鎖** ↔ **可修改**」按鈕，已鎖時該列輸入框停用，新加入的列預設可修改；
  按「儲存燃油價格」或把某列按成「已鎖」都會**立即儲存**並把所有列設回「已鎖」。
  費率是小數文字輸入：輸入 `04.23` 會即時顯示 `4.23`（去掉前導 0、最多 2 位小數），儲存後也是 `4.23`。
  新增或編輯中的列會**固定在原位**（不會邊輸入邊跳行），儲存成功後才依航空公司與日期重新排序；
  按「新增價格列」後游標會放在新列「航空公司」欄的最右邊，直接按 Backspace 即可清除預填的 prefix。
  上方**即時搜尋列**可輸入 prefix／2 碼代號／名稱／生效日期（如 `157`、`QR`、`QATAR`、`2026-10`），
  搜尋命中時**搜尋列正下方**（表格之前）會為每家航空公司輸出**短／中／長程折線圖**（純 SVG、無額外套件）；
  滑鼠移到資料點附近即顯示該日期的三個費率、**較上一筆的升降百分比**（▲ 紅＝升、▼ 綠＝跌）
  與虛線指引；tooltip 底部會標出比較基準日期，第一筆顯示「—」。
  產生時取「航班日期之前最新一列」，並依目的站航程別選欄位；燃油＝C.W. × 費率。
- **其他費用**：共用費用組合，**單一 6 行**（第 1–3 行左欄、第 4–6 行右欄）；公式有
  **G.W. × 費率**、**C.W. × 費率**、燃油、戰險、TC、固定、文字、手動。
  編輯器**最下方**有「模板使用情況」：顯示 `cp_xxx · N 個模板使用中` 並列出所有使用這個組合的模板
  （已停用的模板會標示），修改 6 行前可先確認影響範圍；左側清單的「N 個模板」與此清單使用同一份查詢。
  公式選「燃油附加費」時，提示下方會列出使用此組合的航空公司**目前生效的短／中／長程費率與生效日期**。
  「套用常用 3 行」會放入 Terminal（G.W.，費率可選 1.48／1.68／1.88）／Fuel／Security。
  戰險可勾選「用金句取代金額」，金句預設
  `WEIGHT CHARGE INCLUDES A SECURITY CHARGE OF HKD {rate}`，可自行修改，
  會印在 Other Charges 方格最下方居中（啟用時不印 P51 聲明）。
- **全域設定**：origin／幣別／Rate class／N.V.D.／Declared／Insurance／預付聲明／T/S 字串。
- **反推 / 備份**：從現有 LOT 反推缺少的設定（可回填舊 LOT）、匯出／匯入 JSON、
  還原出廠預設（需**雙重確認**：先按一次展開警告，再輸入「還原」或 `RESET` 才會啟用「確定還原」）。
  每次儲存前的舊版保留在 `data/settings-history`（最多 20 份）。

LOT 頁面會顯示「打單模板」：同一航班若有多家航空公司，會逐個 prefix 選模板；
單張 MAWB 可在編輯器再覆寫（只影響該張）。設定或模板改動後重新產生會建立新版本，
版本紀錄會保存當時的 `templateId` 與 `settingsVersion`。

## 使用流程

1. **新增 LOT**：上傳「航班計劃表」＋「HC HIN LISTING」（LISTING 可選）。
   - LOT 以 `航班號 + 航班日期` 建立，例如 `QR8415/19-OCT`。
   - 兩個檔案欄位都支援拖放，也可以點擊選擇；只接受 `.xlsx`／`.xls`。
   - 欄位標題無法自動辨識時，會開啟「預覽與定義欄位」：可把「未指派」標籤拖到欄位、
     拖曳搬家、雙擊取消，並可調整資料起始列後按「套用欄位定義」。
   - 也可以雙擊「未指派」的標籤，系統會用與匯入相同的標題別名自動找回對應欄位；
     找不到時會在視窗內提示改用拖曳。
   - 從左側 LOT 清單開啟已建立的 LOT 時，同樣會顯示「預覽與定義欄位」；欄寬可拖曳
     表頭右緣調整（雙擊恢復預設），調整結果會記在瀏覽器。
   - 在此功能之前建立的舊 LOT 沒有保留原始航班表，會用已儲存的資料列重建 A–O
     標準欄位，同樣可以「預覽與定義欄位」（套用後資料列不變，版本與手動修改保留）。
     若手上還有原始 xlsx，可用 `npx tsx scripts/backfill-lot-source.ts <LOT ID> <xlsx>`
     換回原始欄位（會先比對 MAWB／目的站／件數／毛重，不一致就中止）。
   - 同一 LOT 重新上傳只會更新來源資料，已產生的版本與手動修改都會保留；
     已不在新航班表的舊 MAWB 會列在 LOT 下方（版本保留、ZIP 不包含）。
2. **選 MAWB**：表格列出所有提單、來源是否有 LISTING、目前版本。
   左側 LOT 清單的搜尋欄可即時過濾航班／日期／目的站。
3. **校對 / 修改**：點 MAWB 開啟編輯器，可改任何欄位，按「儲存草稿」。
4. **產生 PDF**：「產生 PDF」建立新版本；「全部產生」一次處理整班（每批 5 張，
   顯示進度，完成後列出逐張的新增／未變更／失敗與警告）；
   資料不完整（Shipper／Consignee／件數／毛重為空）的 MAWB 會被跳過，
   並列在結果下方的「已跳過」表；需要時仍可單張或勾選後產生；
   「下載 ZIP」把每張 MAWB 的最新版本打包（含 `manifest.csv`）；
   多目的站的檔名會加上目的地，例如 `QR8415-19-OCT_STN-FRA.zip`。

### 版本規則

- 每個 MAWB 各自編號：`+001`、`+002`…
- 只有內容（欄位快照 + 底圖 + 繪製版本）有改變才會 `+1`；完全沒改會回報「未變更」。
- 修改繪製行為（字元轉換、換行等）時請把 `render.ts` 的 `RENDER_VERSION` +1，
  既有版本才會重新產生。
- 版本可「作廢／恢復」：只標記 `voidedAt`，不刪檔；作廢後「目前版本」與 ZIP
  改用最新有效版本，版本號不會重用。
- 手動修改只儲存「與規則不同」的欄位，改回預設值會自動移除；之後更新規則仍會套用。
- 歷史版本永久保留；編輯器的「歷史版本」表可逐一**開啟**或**下載**（`+00x`）。

## 更新紀錄

網站右上角的「更新紀錄」按鈕會顯示 `CHANGELOG.md` 的內容；有新內容時按鈕會出現
小紅點（瀏覽器記住上次看過的標題）。要公告新功能，只要在最上面加一段：

```md
## 2026-10-20 · 主題
- 使用者看得懂的說明
```

伺服器每次請求 `/api/changelog` 都會重新讀檔，修改後重新整理頁面即可，不必重
build 前端；Docker 映像檔也已包含 `CHANGELOG.md`。

## 底圖管理

`app/data/bases/*.pdf`，檔名就是介面上的底圖 ID：

```
data/bases/CNEE_ORANGE.pdf          # ORIGINAL 2 (FOR CONSIGNEE)
data/bases/SHIPPER_ORIGINAL3.pdf    # 待提供
data/bases/PLAIN.pdf                # 待提供
```

把新的底圖 PDF 放進去、重新整理頁面即可選用（伺服器每次讀取目錄）。
`CNEE_ORANGE.pdf` 會在第一次啟動時自動從 `assets/bases` 複製。

> 底圖是 Illustrator 產出、整頁包在一個 OCG 圖層內。程式用 pdf-lib
> 「載入→畫字→存檔」的方式在原文件上加工，已驗證圖層與外觀完全不變。

## 座標是怎樣來的

`src/shared/pdf/layout.ts` 的座標是從 `Outcome Sample/157-69001925+001.pdf`
用 pdfjs 逐段量出來的。樣本 PDF 的底圖被 iLovePDF 縮放過，因此用 77 個
底圖標籤做最小平方擬合，得到 `ref → base` 的轉換（殘差 0.001pt）：

```
x_base = 1.063902 * x_ref - 0.9036
y_base = 1.059266 * y_ref - 14.0805
```

驗證指令會比對 75 段文字的字串與座標：

```bash
npm run verify
# reference stamped runs: 75
# missing: 0, shifted: 0
```

## 規則維護

| 檔案 | 內容 |
|---|---|
| `src/shared/rules/carriers.ts` | prefix → 航空公司 / Issuing Carrier / IATA / RA code / 簽章 |
| `src/shared/rules/destinations.ts` | 目的站全名 + TACT 費率 |
| `src/shared/rules/charges.ts` | 各航空公司其他費用（AWC/FEC/MYC…）與 P51 聲明 |
| `src/shared/rules/commodities.ts` | 舊版商品 → HS code 對照表（目前停用；貨名照航班表原文） |
| `src/shared/flightPlan.ts` | 航班表欄位對應（**用標題名稱比對**，不寫死欄號） |
| `src/shared/listing.ts` | LISTING 索引、`.` 續行、件數/重量彙總 |

`Handling Information`（A27）依照指示**直接採用 S 欄原文**，不再自行拼
`TOTAL / NO S.W.P.M.`；如某班需要補字，請直接改航班表的 S 欄。

貨名（Commodity AD32）同樣**直接採用航班表原文**，不再自動加 HS code 或電池
聲明；只在最後補上 `<CBM>CBM`。舊的 `commodities.ts` 對照表保留但停用。

## 測試

```bash
npm test        # 117 個單元測試（核心邏輯 + 真實 xlsx + 費用 + 編碼 + 報告 + 更新紀錄 + 欄位對應 + 搜尋 + 欄寬 + 舊 LOT 重建 + 設定／模板／遷移／燃油／戰險 + PDF 回歸）
npm run verify  # 與 Outcome Sample 逐段文字比對（npm test 有樣本時也會跑）
npm run report  # 目前 LOT 的檢查報告（reports/<LOT>-audit.md / .csv）
```

## API 摘要

| Method | Path | 用途 |
|---|---|---|
| POST | `/api/flight-plan/inspect` | 欄位預覽（multipart：`flightPlan`、可選 `dataStartRow`／`mapping`）|
| POST | `/api/lots` | 上傳兩個 xlsx（multipart：`flightPlan`、`listing`；可選 `mapping`／`dataStartRow`）|
| GET | `/api/lots` | LOT 清單 |
| GET | `/api/bases` | 可用底圖清單 |
| GET | `/api/changelog` | 更新紀錄（解析 `CHANGELOG.md`）|
| GET | `/api/settings` | 讀取設定（沒有 `settings.json` 時回傳出廠預設）|
| PUT | `/api/settings` | 儲存設定（body `settings` + `baseVersion`；409 = 版本衝突）|
| POST | `/api/settings/reset` | 還原出廠預設 |
| GET/POST | `/api/settings/export`／`import` | JSON 備份／還原 |
| POST | `/api/settings/derive` | 從現有 LOT 反推（dry-run，不改檔）|
| POST | `/api/settings/derive/apply` | 套用反推（可一併回填 LOT 的模板）|
| GET | `/api/templates?q=` | 模板搜尋（prefix／2 碼／名稱／IATA code）|
| PATCH | `/api/lots/:id/profiles` | LOT 依 prefix 選模板（body `prefix`, `templateId`）|
| PATCH | `/api/lots/:id/mawbs/:mawb/profile` | 單張 MAWB 覆寫模板（`templateId` 空 = 跟隨 LOT）|
| GET | `/api/lots/:id` | LOT + MAWB 狀態（含上次的欄位預覽 `inspect`）|
| POST | `/api/lots/:id/flight-plan/inspect` | 重新預覽已保留的航班表（JSON：可選 `mapping`／`dataStartRow`）|
| POST | `/api/lots/:id/remap` | 用已保留的航班表重新套用欄位定義（JSON：`mapping`／`dataStartRow`）|
| GET | `/api/lots/:id/mawbs/:mawb` | 單張 MAWB 的欄位與警告 |
| PATCH | `/api/lots/:id/mawbs/:mawb` | 儲存手動修改 |
| PATCH | `/api/lots/:id/mawbs/:mawb/revisions/:rev` | 標記／取消作廢（body `{"voided":true/false}`）|
| DELETE | `/api/lots/:id/mawbs/:mawb` | 還原為規則內容 |
| POST | `/api/lots/:id/preview` | 即時預覽（不存檔）|
| POST | `/api/lots/:id/generate` | 產生版本（內容未變則不新增）|
| GET | `/api/lots/:id/pdf/:mawb/:rev` | 下載指定版本（加 `?download=1` 為 attachment）|
| GET | `/api/lots/:id/zip` | 最新版本 ZIP |

## 已知限制 / 待辦

- 中文不會嵌入字型，會以 `?` 呈現；API 警告與編輯器（含未儲存草稿）會列出受影響
  欄位與字元。全形冒號 `：` 會自動轉為半形 `:`，其他全形符號仍會變成 `?`。
- 369 的 `CG` 費用原本讀取舊模板的 D 欄，新模板沒有對應欄位，現在留空並警告，需手動輸入。
- 尚未加入登入機制（內網使用）；如需要可加 HTTP Basic。
- 同一 LOT 同時產生或上傳時沒有鎖（last-write-wins）；請避免兩個視窗同時操作同一 LOT。
- 航班表若有多個「有資料」的工作表，目前只讀第一個（目前的檔案 Sheet2/3 為空）。
- 沒有 LOT 刪除與版本清理介面；舊版本與孤兒版本目前只保留、不刪除。
- 「產生 PDF」目前用 Helvetica（不嵌入），檔案約 13KB。
