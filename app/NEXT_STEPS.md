# NEXT STEPS / 交接筆記

> 最後更新：2026-10-18（欄位預覽拖放定義、檔案拖放、搜尋高亮；健檢修正、override 只存差異、路徑驗證、.dockerignore）
> 這份文件給「新對話」接手用：先讀本文件，再讀 `README.md`。

---

## 0. 一句話現況

Web App 已可端到端運作：上傳「航班計劃表 + HC HIN LISTING」→ 建立 LOT →
逐張校對／修改 → 產生套好底圖的 MAWB PDF（`157-69001925+001.pdf`）→ 批次 ZIP。
與 `Outcome Sample/157-69001925+001.pdf` 的 75 段文字**字串與座標全部吻合**。

- 服務位置：`/Users/betata/Desktop/VBA MAWB/app`
- 執行：`npm start` → http://localhost:8080（可能已有背景程序佔用 8080，
  先 `lsof -ti:8080 | xargs kill`）
- 資料：`app/data`（`bases/`、`lots/<LOT>/lot.json`、`pdf/*.pdf`），整包複製即備份

---

## 1. 已完成（Do Not Redo）

| 模組 | 檔案 | 狀態 |
|---|---|---|
| 底圖 round-trip 驗證 | `scripts/roundtrip-base.ts` | 與原底圖 PNG **MD5 完全相同** |
| 座標校正（sample → 底圖） | `src/shared/pdf/layout.ts` | 77 標籤擬合，殘差 0.001pt |
| 航班表解析（用標題對應） | `src/shared/flightPlan.ts` | 37 張 MAWB，欄位自動對應 |
| LISTING 解析（`.` 續行、11 位切 block） | `src/shared/listing.ts` | `15769001925` → 1710kg / P / PMC88203QR / H3 |
| 規則表（carriers / destinations / charges） | `src/shared/rules/*` | 已移植 VBA 全部 prefix；`commodities.ts` 目前停用 |
| MAWB 組裝 | `src/shared/buildMawb.ts` | 費用、SLAC、Loading、聲明、簽章 |
| PDF 繪製 | `src/shared/pdf/render.ts` | Helvetica 不嵌入，約 13KB |
| LOT／版本／覆寫儲存 | `src/server/storage.ts`、`src/server/index.ts` | hash 相同不加版 |
| Web UI | `src/web/App.tsx` | 上傳、清單、編輯、未存預覽、產生、ZIP |
| 測試 | `tests/*.test.ts` | 63 passed（含 PDF 75 段回歸） |
| 檢查報告 | `scripts/report-lot.ts` | `npm run report` → `reports/<LOT>-audit.md` / `.csv` |
| 網站更新紀錄 | `CHANGELOG.md`、`/api/changelog` | 右上角按鈕、未讀紅點 |
| 匯入／版本治理 | `flightFields.ts`、`orphans.ts` | 手動欄位對應、孤兒版本、多目的站 ZIP |
| 黃金比對 | `scripts/verify-sample.ts` | 75/75、0 位移 |

### 健檢修正（2026-10-18）

- 儲存草稿只寫入與規則不同的欄位（`src/shared/overrides.ts`），不再把全部欄位凍結；
  改回預設值會自動移除 override。
- LOT ID 與 PDF 檔名加入白名單驗證，避免 `../` 跳出 `data/lots`。
- LISTING 找不到航班月份工作表時會警告並回退；航班表重複 MAWB 會略過並警告。
- 新增 `.dockerignore`，build context 不再包含 `node_modules`／`data`／`reports`。

### 驗證指令（每次改動後跑）

```bash
cd app
npx tsc --noEmit
npm test
npm run verify     # 需要 ../Outcome Sample/157-69001925+001.pdf
npm run build
npm run report     # 產生目前 LOT 的檢查報告（reports/）
```

---

## 2. 未完成事項（依優先次序）

### P0 — 真正上線前必須處理

- [ ] **補齊 3 種底圖**
  - 已有：`data/bases/CNEE_ORANGE.pdf`（ORIGINAL 2 / FOR CONSIGNEE）
  - 待用戶提供：`SHIPPER_ORIGINAL3.pdf`、`PLAIN.pdf`（無 Shipper/Consignee）
  - 放到 `data/bases/` 即自動出現在 UI 下拉選單（檔名＝ID）
  - ⚠️ 新底圖若尺寸／版面與 CNEE 不同，**必須重新校正**（見第 4 節），
    否則文字會走位。相同 Illustrator 母檔輸出的話可直接沿用。

- [ ] **用「有這批 MAWB」的 HC HIN LISTING 驗一次**
  - 現時 `202610` 只有 `15769000xxx / 15769001xxx`，19-OCT 這班
    （`15769002xxx`）尚未入 LISTING，所以 37 張全部 `hasListing=false`。
  - 取得含這批資料的 LISTING 後，檢查：A32 件數、C32 重量、M32 計費重量、
    ULD/Contour、`ALL LOADED ONTO …` 是否正確。

- [ ] **369 的 CG 費用**：VBA 讀舊模板 D 欄（已不存在）。
  現時 `charges.ts` 標記 `manual` → 留空並警告，需人工輸入。
  若你確認新公式（例如分單件數 × 5），告知即可改成規則。

- [ ] **TACT 匯入的三字碼**：753 個城市已從 PDF 匯入「待補」清單，三字碼要人手填
  （TACT rate book 只有城市名＋2 碼國別）。填好按 Enter 即加入目的站；未用的可刪除。

- [ ] **TACT MIN 的印法**：MIN 套用時，Rate 欄現時印「最低收費金額」（Rate class `M`、
  Chargeable weight 保持實際重量）。若你們的 MAWB 慣例是印 `MIN ÷ 計費重量` 或其他寫法，
  告知即可調整（`src/shared/settings/tact.ts` 的 `pickTact`）。

- [ ] **P51 費用聲明位置**：65 / 180 / 828 / 933 才有此聲明。
  目前 y 座標是依列高推算（`layout.ts` 註解 `estimated`），未經樣本驗證。
  需要該航空公司的一張成品 PDF 來校正；現時程式會顯示警告。

- [x] **資料不完整的 MAWB 改為預設跳過**（2026-10-18）
  - 判斷條件：Shipper／Consignee 空白、件數或毛重為 0。
  - 「全部產生」與 API 未指定清單時只處理完整列；單張或明確勾選仍可產生。
  - 目前 9 張：`157-69002511 / 69002500 / 69001866 / 69001870 / 69001881 /
    69001892 / 69001903 / 69002555`（全空）、`157-69002544`（缺 Shipper／Consignee）。
  - 仍待你確認這 9 張是尚未建單，還是解析到不該有的列。

- [ ] **登入（可選）**：內網使用目前無驗證。如要，加 HTTP Basic
  （`APP_PASSWORD` 環境變數）＋ 只保護 `/api/*`。

### P1 — 使用體驗

- [x] 批次產生時顯示進度與逐張結果（每批 5 張顯示「產生中 n/N」，完成後列出
      新增／未變更／失敗、警告與該版本連結；另列被跳過的不完整 MAWB 與缺欄位）。
- [x] 版本列表 UI：可查看／下載每一個 `+00x`（編輯器列出底圖與產生時間；
      `?download=1` 以 attachment 下載）。
- [x] 「作廢版本」：只標記 `voidedAt`、不刪檔；作廢後「目前版本」與 ZIP
      改用最新有效版本，版本號不重用。
- [x] 網站「更新紀錄」：右上角按鈕讀 `CHANGELOG.md`，有新內容顯示紅點；
      內容由 `/api/changelog` 即時解析，改檔案不用重 build。
- [x] 同一 LOT 內多個目的站（`destinations[]` 已存在）：ZIP 檔名會加上
      `_STN-FRA`；單一目的站維持原檔名。
- [x] 欄位對應失敗時的手動對應 UI：顯示欄位預覽與自動偵測標籤，「未指派」可拖到欄位、
      拖曳搬家、雙擊取消，並可調整資料起始列後重新匯入。
- [x] 重新上傳後，已不在新航班表的 MAWB 會在 LOT 下方列出（版本保留、
      ZIP 不包含），可直接開啟舊版本。
- [x] 缺少 LISTING 時 UI 更明顯：LOT 摘要顯示「n/N 張沒有對到 LISTING」，
      表格以「缺」標記；資料不完整另有「資料不全」標記。

### P2 — 技術債 / 加固

- [x] 非 WinAnsi 字元（中文）目前會換成 `?`：`src/shared/encoding.ts` 會指出
      哪個欄位與哪些字元受影響，API 警告與 UI（含未儲存草稿）都會顯示。
- [x] LISTING 只讀當月 sheet（約 340ms → 78ms）；找不到月份時回退整本讀取。
- [ ] Docker 未實測（本機無 Docker）；找有 Docker 的機器跑一次 `docker compose up --build`。
- [x] PDF 文字回歸已納入 `npm test`：與樣本比對 75 段文字座標（樣本不存在時自動 skip）。
- [ ] Playwright E2E（上傳 → 產生 → 下載）與 CI pipeline。
- [x] 動態搜尋：LOT 清單提供一個可自由輸入的搜尋欄，即時過濾航班／日期／目的站，
      命中文字以黃色標示。
- [x] 匯入欄位支援拖放：航班計劃表與 LISTING 都可拖檔或點擊選擇，非 Excel 會提示。
- [x] 舊 LOT 開啟時自動顯示「預覽與定義欄位」：原始航班表保留在
      `data/lots/<id>/source/`，可直接重新套用欄位定義（版本與手動修改不受影響）。
      沒有原始檔的舊 LOT 會用已儲存資料列重建 A–O 標準欄位，仍可定義欄位
      （重建→再解析已驗證 0 差異）；必要時用 `scripts/backfill-lot-source.ts`
      換回原始檔。
- [x] 預覽表欄寬改為一致預設並可拖曳調整（雙擊恢復、可重設、記在瀏覽器）。
- [x] 「未指派」標籤雙擊自動依標題別名找回欄位（與匯入同一套比對規則）。
- [x] 設定頁（模板／航空公司／簽發代理／目的站／TACT／費用組合／全域），含驗證、歷史、
      JSON 匯出匯入、還原出廠；LOT 依 prefix 選模板、單張 MAWB 可覆寫。
- [x] 「從現有 LOT 反推」建立缺少的模板與主檔（可回填舊 LOT，可重複執行）。
- [x] Prefix 一律 3 位（65 → 065）；簽發代理以「公司名 / 城市」印出，簽名公司改由模板設定。
- [x] 其他費用 6 行＋G.W./C.W. 公式；Terminal／Fuel／Security 常用 3 行；戰險金句。
- [x] 「航司燃油價格」表（Airline / Effective Date / 短中長程），依航班日期取生效費率。
- [ ] 同一 LOT 同時產生／上傳的競態：目前 last-write-wins，必要時加 per-LOT 鎖。
- [ ] 航班表若有多個「有資料」的工作表，目前只讀第一個（實際檔案 Sheet2/3 為空）。
- [ ] LOT 刪除／孤兒版本清理介面（目前只保留，不提供刪除）。
- [ ] 稽核紀錄（誰在何時產生哪個版本）；目前只有 `createdAt`。
- [ ] 若日後要支援中文，需改為嵌入 CJK 字型（會增加檔案大小，違背 10–15KB 目標）。

---

## 3. 重要設計限制（改動前必讀）

1. **不要改 `layout.ts` 的座標除非重新校正**：所有值都是 sample 原始座標，
   經 `REF_TO_BASE` 轉成底圖座標。直接改會整體走位。
2. **底圖含 Illustrator OCG 圖層**：必須用 `PDFDocument.load(base)` 原地畫字再
   `save()`；**不可** `copyPages` 到新文件（會掉 `/OCProperties`，整頁可能空白）。
3. **字型是 Helvetica（標準 14 字型、不嵌入）**：只能 WinAnsi；
   這樣才能維持 10–15KB。若改嵌入字型，大小與目標都會變。
4. **A27 Handling 直接採用航班表 S 欄原文**（用戶明確要求）；
   不要自行加 `TOTAL… / NO S.W.P.M.`。S 欄空白時才自動生成 TOTAL 行並警告。
5. **件數有兩個來源**：A32 用 LISTING 彙總（P 類型＝1）；A35 SLAC 用航班表件數。
6. **其他費用全部是「每公斤」**（M32 是計費重量），不是每 CBM。
7. **157 的計費重量** = `Ceiling(max(LISTING 重量, 航班表計費重量), 0.5)`。
8. **貨名（Commodity AD32）直接採用航班表原文**（用戶 2026-10-18 指示），
   不自動加 HS code／電池聲明；只在後面補 `<CBM>CBM`。
9. **資料不完整的列不參與「全部產生」**：Shipper／Consignee 空白或件數／毛重為 0
   的 MAWB 會被跳過（單張／明確勾選仍可產生），判定在 `src/shared/validation.ts`。
10. **繪製行為變更要加 `RENDER_VERSION`**：版本 hash 含 `RENDER_VERSION`
    （`src/shared/pdf/render.ts`）；改字元轉換／換行／字型時必須 +1，否則舊版本
    會被判定「未變更」而不重產。
11. 修改規則表後，至少跑 `npm test` ＋ `npm run verify`。

---

## 4. 若要重新校正座標（換底圖時）

1. 先確認新底圖與 `Outcome Sample/157-69001925+001.pdf` 的關係：
   ```bash
   npx tsx scripts/calibrate.ts 'assets/bases/NEW_BASE.pdf' '../Outcome Sample/157-69001925+001.pdf'
   ```
   會印出 `ref → base` 的 scale / offset（比對底圖標籤，殘差應 < 0.01pt）。
2. 把新數值填入 `src/shared/pdf/layout.ts` 的 `REF_TO_BASE`。
3. `npm run verify` 應仍是 75/75（verify 會用同一組轉換比對）。
4. 目視檢查一次 `sips -s format png` 轉圖。

> 相關工具：`scripts/extract-text.ts`（抽文字座標）、`scripts/compare-pdf.ts`
> （像素差異）、`scripts/measure-shift.ts`（平移量）、`scripts/inspect-sources.ts`
> （解析兩個 xlsx 的摘要）。

---

## 5. 檔案地圖

```
app/
  src/shared/            純邏輯（前後端共用、無 DOM）
    flightPlan.ts        航班表：標題→欄位、37 列
    listing.ts           LISTING：索引、`.` 續行、件數/重量彙總
    buildMawb.ts         規則套用 → MawbDocument / MawbDisplay
    assemble.ts          建置 + 覆寫 + 編碼警告（server 與報告共用）
    audit.ts             檢查報告：逐張警告、彙總、資料完整性
    encoding.ts          非 WinAnsi 字元偵測（會被印成 `?` 的欄位）
    fieldLabels.ts       欄位顯示名稱（UI 與警告共用）
    flightFields.ts      航班表欄位定義／標題別名（解析與對應 UI 共用）
    orphans.ts           已不在新航班表、但仍有版本的舊 MAWB
    revisions.ts         有效版本／最大版本號（作廢規則）
    search.ts            LOT 清單的即時搜尋比對
    rules/               carriers / destinations / charges / commodities
    pdf/layout.ts        所有欄位座標 + REF_TO_BASE
    pdf/render.ts        pdf-lib 繪製、換行、溢出偵測
  src/server/            Fastify + 檔案式儲存 + API
  src/web/               React UI（App.tsx / api.ts / styles.css）
  tests/                 63 個測試（含真實 xlsx 與 PDF 回歸）
  scripts/               驗證與校正工具（dev only；`report-lot.ts` 產生檢查報告）
  assets/bases/          內建底圖（首次啟動複製到 data/bases）
  CHANGELOG.md           網站「更新紀錄」的來源
  data/                  執行期資料（git ignore）
```

---

## 6. 目前 demo 資料

- LOT `QR8415_2026-10-19`：37 張 MAWB（28 張資料完整、9 張不完整）
- `157-69002242`：`+001` ~ `+003`（`+002` 含一次測試用的人工修改，
  已 DELETE 覆寫；版本檔仍在，屬正常歷史）
- 因為 `RENDER_VERSION` 已加到 2，現有 PDF 仍是舊繪製結果；按一次「全部產生」
  會讓 28 張完整 MAWB 各 `+1`，9 張不完整會跳過。
- 想從乾淨狀態開始：停伺服器 → 刪 `app/data` → 重啟（會自動複製底圖）
