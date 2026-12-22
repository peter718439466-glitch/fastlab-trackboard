# FastLab 全港運動場開放時間板（自動對康文署 Excel 版）

本套件每日自動從康文署官方網站下載 **22 個運動場**（已剔除元朗大球場、長洲運動場、粉嶺遊樂場）的 **無障礙版本 Excel 緩步跑時間表（.xls / .xlsx）**，自動解析成 `schedules.json`，並更新到 GitHub Pages 網頁看板（綠格＝可使用，深灰格＝不能使用）。

## 部署步驟（約 3 分鐘，免費免開電腦）

1. 在 GitHub 建立一個新 Repository（例如 `fastlab-trackboard`）。
2. 將本資料夾內全部檔案上載到 Repository（包括隱藏資料夾 `.github/workflows/update_tracks.yml`）。
3. 進入 **Settings → Pages**，Source 選擇 **Deploy from a branch** → `main` / `/ (root)` → Save。
4. 進入 **Actions → Update LCSD Track Schedules (Excel)**，按 **Run workflow** 即可立即執行第一次 Excel 抓取；之後每日香港時間 **06:00** 會自動更新！

## 本地手動測試

```bash
pip install requests beautifulsoup4 pandas openpyxl xlrd
python scraper.py
```

完成後會生成 `schedules.json`，`index.html` 開啟時會自動讀取並顯示最新官方 Excel 數據。
