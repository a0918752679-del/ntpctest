# 新北市噪音車管理系統 V24 Google Sheet 連動版

本封包可直接部署於 Zeabur，沿用 V23 架構，新增 Google Sheet / Excel 資料連動。

## V24 重點

- 後台新增「Google Sheet 連動範本」下載。
- 後台上傳 Excel 後會直接更新系統資料。
- 支援 Google Sheet 匯出 xlsx URL，即時同步成果、月份、行政區、設備、百大點位、陳情趨勢。
- LINE Bot 新增：
  - `陳情趨勢`
  - `陳情同期比`
  - `百大點位`
  - `淡水區百大`
  - `土城區百大`
- 法規中心與每日新聞功能沿用 V23。

## 必填環境變數

```env
PUBLIC_BASE_URL=https://newtaipeinoise.zeabur.app
DASHBOARD_URL=https://noise115.zeabur.app
FIELD_REPORT_URL=https://out115.zeabur.app
HOTSPOT_URL=https://ntpcnoisely.zeabur.app/login
ADMIN_PASSWORD=請填入後台管理密碼
SESSION_SECRET=請填入64字元以上隨機字串
LINE_CHANNEL_ACCESS_TOKEN=你的LINE長期Access Token
LINE_CHANNEL_SECRET=你的LINE Channel Secret
```

## 選填：Google Sheet 自動同步

將 Google Sheet 設定為可讀取，或使用具權限的匯出連結：

```env
GOOGLE_SHEET_XLSX_URL=https://docs.google.com/spreadsheets/d/<SHEET_ID>/export?format=xlsx
GSHEET_SYNC_INTERVAL_MIN=60
```

若不設定，也可以在後台手動上傳 `.xlsx` 更新。

## 後台操作

```text
https://newtaipeinoise.zeabur.app/admin.html
```

登入後可使用：

- 下載 Google Sheet 連動範本
- 上傳 Excel 並更新系統數據
- 從 Google Sheet 立即同步
- 一鍵建立／更新 LINE 圖文選單
- 立即更新法規新聞

## 部署後檢查

```text
https://newtaipeinoise.zeabur.app/healthz
```

應顯示：

```json
{"ok":true,"service":"newtaipei-noise-control-system-v24-gsheet-sync"}
```
