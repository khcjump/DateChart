# DateChart

Excel Gantt Chart Tools / Excel 甘特圖與專案管理追蹤工具

## 推薦版本（無 VBA 新改寫版）

- **主檔案**：[`DateChart2_v2.0_NoVBA.xlsx`](DateChart2_v2.0_NoVBA.xlsx)（7 個工作表／0 VBA）
- **說明簡報**：[`DateChart2_v2.0_NoVBA.pptx`](DateChart2_v2.0_NoVBA.pptx)（16:9 新版簡報，含實機畫面與功能對照）

完全移除 VBA 巨集、`UserForm`、ActiveX 控制項與個人憑證，改採 **100% 純 Excel 公式**、條件式格式、資料驗證、原生欄位群組與內建圖表重寫。免開啟巨集權限、無安全性警告，支援 Windows Excel、Mac Excel、Excel 網頁版、Google 試算表與 LibreOffice Calc。

### 主要工作表（7 頁）

| 工作表 | 說明 |
| --- | --- |
| `Program` | 主畫面：預建 100 列工作項目與 92 欄單一動態時間軸（`Q:DD`），`A5` 下拉選單即時切換 **日別（92 天）／週別（92 週，約 21 個月）**，含自動今日紅線、週末底色、欄位群組折疊（`[1]`／`[2]`）、狀態連動進度、AUTOFIX 應達進度、延誤警示徽章與一鍵 `mailto:` 寄信。 |
| `Dashboard` | 新增專案進度儀表板：KPI 卡片、任務狀態占比圓環圖、負責人工作量長條圖與前 10 筆警示預覽。 |
| `Alert` | 動態警示與待辦清單：免按 Reload 按鈕，支援 4 種篩選模式（延誤警示／預先警示 N 日內／全部未完成／已完成）與一鍵 `mailto:` 寄信連結。 |
| `Contact` | 聯絡人清單（100 筆）：多筆共用相同「簡稱」（如 `RD`、`全部`）時自動合併所有 Email（以 `;` 分隔）。 |
| `Export` | 取代原 Outlook 匯出巨集：自動產生 **Outlook 行事曆 CSV**、**Outlook 工作 CSV** 與跨平台 **iCalendar (`.ics`)** 內容（自動排除空白、`S=1` 及已完成工作）。 |
| `Config` | 集中管理專案代號、自動／自訂編號模式、甘特圖符號、週別專案開始日、日別今日回顧天數 `N` 與郵件欄位開關。 |
| `Readme` | 內建完整使用說明、原 VBA 功能對照表與擴充／匯入技巧。 |

### 快速開始

1. 下載並開啟 [`DateChart2_v2.0_NoVBA.xlsx`](DateChart2_v2.0_NoVBA.xlsx)（免啟用巨集）。
2. 於 `Config` 設定專案代號與時間軸預設值，於 `Contact` 維護聯絡人與群組簡稱。
3. 於 `Program` 第 9～108 列輸入任務資料；透過 `A5` 切換日／週檢視，透過 `G2` 與 `C2`/`E2` 調整起算年月。
4. 任務超過 100 列時，複製第 108 列並在該列按右鍵「插入複製的儲存格」即可自動延伸公式與格式。

---

## 目錄結構

```text
DateChart/
├── DateChart2_v2.0_NoVBA.xlsx      # 最新無 VBA 完整版 Excel（推薦使用）
├── DateChart2_v2.0_NoVBA.pptx      # 最新無 VBA 使用說明簡報（10 頁）
├── README.md                       # 專案說明文件
├── archive/                        # 舊版 VBA 檔案歸檔區
│   ├── DateChart2_v1.4.1.14.xlsm
│   ├── DateChart2_v1.4.1.13.xlsm
│   ├── DateChart2_v1.4.1.13.xls
│   ├── DateChart2.ppt              # 舊版說明簡報
│   ├── password.txt                # 舊版 VBA 專案密碼
│   └── 使用憑證DERX509匯出.cer      # 舊版巨集簽章憑證
└── example/
    └── 待結帳購物車算算上雲2025Q2.xlsm  # 舊版實際專案範例
```

## 舊版歸檔說明（`archive/`）

舊版含巨集檔案已統一移至 [`archive/`](archive/) 目錄保存：

- 因使用 VBA 巨集功能，需啟用巨集權限才能執行。
- 內含個人憑證（`使用憑證DERX509匯出.cer`），需加入信任以提供運作；不建議不檢查憑證。
- 新專案建議直接使用根目錄的 [`DateChart2_v2.0_NoVBA.xlsx`](DateChart2_v2.0_NoVBA.xlsx)。