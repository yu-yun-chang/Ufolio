# Ufolio 📊 — 股票損益追蹤 PWA

可安裝到手機桌面的股票損益追蹤 App，採用平均均價法，資料自動同步至 Google 雲端。

## 功能特色
- ✅ 平均均價法計算損益
- ✅ 成本回收率分析（是否已回本）
- ✅ 資料儲存於 Google Drive App Data（私密、自動同步）
- ✅ PWA — 可安裝到 iOS / Android / 電腦桌面
- ✅ 支援離線瀏覽

---

## 部署步驟

### 1. 修改 vite.config.js
將 `base` 改成你的 GitHub repo 名稱：
```js
base: '/你的repo名稱/',
```

同步更新 `index.html` 裡的 icon 路徑：
```html
<link rel="apple-touch-icon" href="/你的repo名稱/apple-touch-icon.png" />
```

### 2. 安裝套件
```bash
npm install
```

### 3. 推上 GitHub
```bash
git init
git add .
git commit -m "init Ufolio PWA"
git remote add origin https://github.com/你的帳號/你的repo名稱.git
git push -u origin main
```

### 4. 部署
```bash
npm run deploy
```

### 5. 開啟 GitHub Pages
GitHub repo → Settings → Pages → Source 選 `gh-pages` 分支。

網址：`https://你的帳號.github.io/你的repo名稱/`

---

## Google Drive 連接設定（一次性）

1. [Google Cloud Console](https://console.cloud.google.com) 建立專案
2. 啟用 **Google Drive API**
3. OAuth 同意畫面 → 外部 → 加入測試使用者（你的 Google 帳號）
4. 憑證 → OAuth 2.0 用戶端 ID → 網頁應用程式
5. 已授權的 JavaScript 來源填入 `https://你的帳號.github.io`
6. 複製 Client ID，貼入 App 內「登入 Google」設定畫面

---

## 手機安裝方式

**Android（Chrome）：** 瀏覽器會自動跳出安裝提示，或點選右上角選單 → 「安裝應用程式」

**iPhone（Safari）：** 分享按鈕 → 「加入主畫面」

## 本機開發
```bash
npm run dev
```
