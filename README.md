# 🪟 Windows 工具箱 MAX

給新機部署與日常維護用的 Windows 工具箱

裝完系統後要做的設定、常開的系統工具，集中在同一個視窗裡。

<p align="center">
  <img src="https://raw.githubusercontent.com/zz22558822/Windows_Toolbox_Max/refs/heads/main/img/Windows_Toolbox_Max.png" alt="Windows Toolbox MAX" width="800">
</p>

---

## ✨ 功能說明

### 🚀 部署

- **快速部署**：電源、右鍵選單、桌面圖示、副檔名、字型、網址捷徑，勾選後一次套用。
- **網址捷徑**：維護一份網址清單，一鍵建立到公用桌面，所有使用者都看得到。可從桌面匯入現有捷徑，也能匯入、匯出 JSON。
- **電源設定**：螢幕、硬碟、待機、休眠的逾時時間，插電與電池同時套用。
- **印表機驅動**：掃描資料夾內的 INF 並批次安裝。
- **字型安裝**：整個資料夾一次裝進系統，可包含子資料夾。
- **桌面圖示**、**檔案總管**：本機、控制台等圖示，以及舊版右鍵選單、副檔名等常用選項。

### 🔄 延長更新

- 把 Windows「暫停更新」的期限延長到指定日期，可用月曆挑選，也有 1、3、6 個月與 1 年、100 年的快速選項。
- 做法是改登錄裡的最大暫停天數與暫停期限，不需要額外服務或排程。可隨時「恢復預設」。

### 🛠️ 系統工具

- 授權檢測、詳細授權資訊、金鑰與 Win 鍵狀態。
- 系統修復：`sfc`、`DISM` 三件套、`chkdsk` 等，用獨立的命令視窗執行，看得到進度。
- 家用版補裝群組原則編輯器（`gpedit.msc`）。
- 啟用舊版 Windows 相片檢視器。
- 取得目前使用者與本機帳號的 SID。
- 開啟 netplwiz 的「使用者必須輸入使用者名稱和密碼」選項，方便設定自動登入。
- 桌機模式下啟動 Windows 觸控鍵盤。
- 另外整理了常用的系統主控台、網路診斷與資料夾捷徑，卡片上會寫出實際執行的指令。

---

## ▶️ 執行方式

### 📦 推薦使用（已打包版本）

一般使用者建議直接下載已打包完成的版本，無需另外安裝 Python 或 PyQt6。

[**⬇️ 前往 GitHub Releases 下載最新版**](https://github.com/zz22558822/Windows_Toolbox_Max/releases/latest)


### 🐍 執行 Python 原始碼

只有在需要直接執行 `.py` 原始碼時，才需要使用以下方式。

#### 📋 系統需求

- Windows 10 / 11
- Python 3.10 以上

#### 📥 安裝與啟動

```powershell
pip install PyQt6
python Windows_Toolbox_Max.py
```

### 🔐 系統管理員權限

多數功能會寫入系統設定，需要系統管理員權限。

沒有的話程式啟動時會自動要求提升；拒絕的話仍可進入，但相關功能會失敗。

---

## ⚙️ 設定檔

所有設定都存在程式旁的 `Windows_Toolbox_Max_Settings.json`。

檔案損壞時會先備份成 `.broken.json` 再重新開始，不會直接覆蓋。

### 📁 預設資料夾

參數 `Printers` 與 `Fonts` 是預設的驅動與字型資料夾，放在裡面就不必每次重選。

路徑在程式資料夾底下時會存成相對路徑，整個資料夾複製到別台電腦也能用。

---

## 🏗️ 打包

### 🪟 PyInstaller

PyInstaller 打包使用 `Windows_Toolbox_Max.spec` + `ver.txt`：

```powershell
python -m PyInstaller Windows_Toolbox_Max.spec ^
  --distpath build ^
  --workpath build\work ^
  --noconfirm ^
  --clean
```

### ⚡ Nuitka (C)

使用以下指令打包：

```powershell
python -m nuitka Windows_Toolbox_Max.py ^
  --mode=onefile ^
  --enable-plugin=pyqt6 ^
  --windows-console-mode=disable ^
  --windows-icon-from-ico=LOGO.ico ^
  --company-name="Chek" ^
  --product-name="Windows_Toolbox_Max" ^
  --file-version=1.0.0 ^
  --product-version=1.0.0 ^
  --file-description="Windows 工具箱 MAX" ^
  --copyright="Copyright © 2026 Chek" ^
  --noinclude-qt-plugins=tls,networkinformation,generic,iconengines ^
  --noinclude-dlls=opengl32sw.dll ^
  --noinclude-dlls=d3dcompiler_47.dll ^
  --nofollow-import-to=tkinter,unittest,pydoc,distutils,setuptools,pip,test ^
  --python-flag=no_docstrings ^
  --python-flag=no_asserts ^
  --output-filename=Windows_Toolbox_Max.exe ^
  --output-dir=build ^
  --remove-output
```

---

## ⚠️ 注意事項

- 修改登錄、安裝驅動與字型、DISM 這類操作都會真的改系統，執行前請確認內容。
- 延長更新只調整暫停期限，期間內不會收到任何更新，包含安全性更新。
- 家用版 `gpedit` 的部分原則選項不一定生效，裝完若打不開請重新開機再試。
- 舊版相片檢視器依賴系統內建的 `PhotoViewer.dll`，被移除的系統上無法啟用。
