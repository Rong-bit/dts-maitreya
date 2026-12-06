# 妙華蓮華經 - 佛經閱讀系統

<div align="center">

## 🌐 [**點擊這裡立即訪問靜網版本** →](https://rong-bit.github.io/dts-maitreya/)

[![靜網版本](https://img.shields.io/badge/🌐-靜網版本-00AA00?style=for-the-badge&logo=github&logoColor=white)](https://rong-bit.github.io/dts-maitreya/)
[![GitHub 倉庫](https://img.shields.io/badge/GitHub-源代碼-blue?style=for-the-badge&logo=github)](https://github.com/Rong-bit/dts-maitreya)

> **架構**：前端用 **GitHub Pages 靜網**；經文／同音字資料仍來自 **Google 試算表**，由 Apps Script 公開 API 提供。  
> 修改 `Code.gs` 後必須 **重新部署 Web App**（執行身分：我；存取權：任何人）。

---

</div>

這是佛經閱讀與翻譯系統：靜態前端 + Google 試算表資料，提供經文閱讀、語音朗讀、同音字顯示、AI 翻譯等功能。

### 📍 快速連結

- **🌐 [靜網版本（推薦）](https://rong-bit.github.io/dts-maitreya/)** - GitHub Pages 前端，資料讀自試算表
- **🔧 [Apps Script API／舊版內嵌頁](https://script.google.com/macros/s/AKfycbxzWiK-jRfWXS2M9AuIFG3rK0_GveXn3UvtEWhu3Yv2M3HD-ZvWSJQ4miEi5-WdOANsqQ/exec)** - 資料 API 與可選的 GAS 內嵌介面
- **📦 [GitHub 倉庫](https://github.com/Rong-bit/dts-maitreya)** - 源代碼和文檔

## 專案結構

- `Code.gs` - Google Apps Script（讀試算表 + 公開 JSONP API）
- `index.html` - 靜網／GAS 共用前端
- `docs/index.html` - Pages `/docs` 說明頁（若來源設為根目錄，請開倉庫根網址）

## 功能特色

### 核心功能
- 📖 經文閱讀與顯示
- 🔊 語音朗讀功能（支援多種語音）
- 🔤 同音字顯示功能
- 🤖 AI 翻譯功能（使用 Gemini 2.5 Flash）

### 進階功能
- 🔍 全文搜尋
- 📑 書籤管理
- 📊 閱讀進度追蹤
- 🎨 字體大小調整
- 🔁 重複播放功能

## 部署說明

### 靜網（GitHub Pages）+ 試算表 API

1. 將最新 `index.html`、`Code.gs` 推上 GitHub（Pages 來源建議：**Deploy from branch → `/ (root)`**）
2. 在 Google Apps Script 編輯器貼上最新 `Code.gs`
3. **部署 → 管理部署作業 → 編輯 → 新版本**
   - 執行身分：**我**
   - 誰可以存取：**任何人**
4. 確認 `index.html` 內 `DATA_API_URL` 與 Web App `/exec` 網址一致
5. 瀏覽器強制重新整理（必要時清除該站 Service Worker）

### 方法一：使用 clasp（推薦）

1. 安裝 clasp：
```bash
npm install -g @google/clasp
```

2. 登入並創建項目：
```bash
clasp login
clasp create --type webapp --title "佛經閱讀系統"
```

3. 推送代碼：
```bash
clasp push
```

4. 部署：
```bash
clasp deploy
```

### 方法二：手動上傳

1. 前往 [Google Apps Script](https://script.google.com/)
2. 創建新專案
3. 複製 `Code.gs` 內容到 `Code.gs`
4. 創建 HTML 文件，命名為 `index.html`，複製 `index.html` 內容
5. 部署為網路應用程式

## 使用說明

1. 在 Google Sheets 中建立工作表，格式如下：
   - 第 1 行：品名列（奇數欄）和翻譯說明（偶數欄）
   - 第 2 行開始：經文內容

2. 設置 API 金鑰：
   - 在 GAS 編輯器中運行 `設置 API 金鑰`
   - 輸入您的 Gemini API 金鑰

3. 訪問應用：
   - **線上版本**：[直接訪問](https://script.google.com/macros/s/AKfycbxzWiK-jRfWXS2M9AuIFG3rK0_GveXn3UvtEWhu3Yv2M3HD-ZvWSJQ4miEi5-WdOANsqQ/exec)
   - 或部署後獲得 URL 並在瀏覽器中訪問

## 功能說明

### 全文搜尋
- 在搜尋框輸入關鍵字即可搜尋當前品名中的內容
- 支援即時搜尋（防抖處理）

### 書籤功能
- **電腦版**：`Shift + Ctrl + 點擊` 經文行
- **手機版**：長按經文行（0.8秒）或點擊右上角書籤按鈕
- 點擊「書籤」按鈕可查看所有書籤

### 閱讀進度
- 自動記錄：點擊任何經文行自動保存
- 恢復進度：點擊「進度」按鈕跳轉到上次閱讀位置

## 技術架構

- **前端**：HTML5 + CSS3 + JavaScript (ES6+)
- **後端**：Google Apps Script
- **AI 翻譯**：Google Gemini 2.5 Flash API
- **數據存儲**：Google Sheets + PropertiesService

## 授權

本專案僅供學習和研究使用。

## 更新日誌

### 最新版本
- ✅ 新增全文搜尋功能
- ✅ 新增書籤管理功能
- ✅ 新增閱讀進度追蹤
- ✅ 優化手機版體驗
- ✅ 改進代碼結構和性能

