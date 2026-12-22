# DateChart2 Python 版本改寫說明

本文件記錄將 [DateChart2_v1.4.1.14.xlsm](DateChart2_v1.4.1.14.xlsm) 內建之 Excel VBA 巨集改寫為跨平台 Python 工具的變更內容與執行方式。

---

## 1. 新增檔案結構

所有 Python 相關程式碼、設定與測試皆置於 `python/` 目錄下，不影響既有 `.xls` / `.xlsm` / `.ppt` 檔案：

- `python/pyproject.toml`：專案設定與依賴管理（`openpyxl>=3.1.5`，開發測試依賴 `pytest>=8.0.0`，Python `>=3.11`），註冊 `datechart` CLI 入口。
- `python/README.md`：簡要功能對照與指令說明。
- `python/src/datechart/__init__.py`：套件匯出介面。
- `python/src/datechart/config.py`：讀取 `Config` 工作表參數與定義全域欄位／列位常數。
- `python/src/datechart/workbook.py`：`.xlsm` / `.xlsx` 讀寫、欄寬隱藏／顯示、進度百分比格式化與公式日期解析。
- `python/src/datechart/gantt.py`：日／週甘特圖切換、跳至今日年月、任務序號重算、狀態與完成率連動，以及 `Alert` / `Contact` 工作表顯示控制。
- `python/src/datechart/alert.py`：依預先警示天數篩選未完成任務並寫入 `Alert` 工作表（含 `通知,不通知` 資料驗證）。
- `python/src/datechart/export.py`：跨平台匯出 `.ics`（`VTODO` 待辦與 `VEVENT` 全天行事曆）及 `.eml` 郵件草稿。
- `python/src/datechart/cli.py`：CLI 子命令與互動式文字選單（`menu`）。
- `python/tests/test_datechart.py`：針對 `DateChart2_v1.4.1.14.xlsm` 的單元與端對端測試。

---

## 2. VBA 與 Python 模組對照及調整重點

| 原 VBA 模組 | Python 模組 | 主要變更與跨平台調整 |
| --- | --- | --- |
| `GB.bas` | `datechart.config` | 保留 `ROW_ITEM_START = 9`、`COL_*` 欄位常數與 `Config` 工作表讀取邏輯。 |
| `UserForm2.frm`<br>`Sheet1.cls`<br>`Sheet5.cls` | `datechart.gantt` | 實作 `switch_dayview`、`switch_weekview`、`redraw`、`jump_to_today`、`refresh_tasks`、`apply_outlook_visibility`。狀態更新為「已完成 / 未開始 / 延期」時，寫入數值 `1.0` / `0.0` 並套用 `0%` 格式，確保 Excel 甘特圖公式比較正常。 |
| `SendMailAlert.bas`<br>`Sheet4.cls` | `datechart.alert` | 實作 `alert_delay(days)`，篩選 `狀況 != "已完成"` 且 `預定結束日期 < 今日 + days` 的任務寫入 `Alert` 工作表並加上下拉驗證。 |
| `ExportOutlook.bas`<br>`SendMail.bas` | `datechart.export` | 原 VBA 仰賴 Windows MS Outlook COM (`CreateObject("Outlook.Application")`)；Python 版改為跨平台標準格式：<br>• `execle2outlook` → `export_tasks_ics`（輸出 `VTODO` `.ics`）<br>• `execle2outlook_sched` → `export_calendar_ics`（輸出全天 `VEVENT` `.ics`，結束日 `+1` 天）<br>• `Send_Msg` / `alert_mailall` → `generate_task_email` / `generate_alert_emails`（比對 `Contact` 工作表產生 UTF-8 `.eml` 草稿） |
| `UserForm2` UI | `datechart.cli` | 以 `argparse` 提供子命令，並以 `menu` 子命令提供互動式控制面板。預設將修改結果另存為 `_py.xlsx`（無巨集格式），亦可透過 `--keep-vba` 或 `--in-place` 指定輸出行為。 |

---

## 3. 執行方式

請於 `python/` 目錄下透過 `uv` 執行：

```bash
cd python

# 檢視專案設定與任務清單
uv run datechart info ../DateChart2_v1.4.1.14.xlsm

# 切換甘特圖視圖並輸出為無巨集的 .xlsx
uv run datechart weekview ../DateChart2_v1.4.1.14.xlsm -o out.xlsx
uv run datechart dayview ../DateChart2_v1.4.1.14.xlsm -o out.xlsx
uv run datechart redraw ../DateChart2_v1.4.1.14.xlsm -o out.xlsx
uv run datechart today ../DateChart2_v1.4.1.14.xlsm -o out.xlsx

# 重整序號與狀態進度
uv run datechart refresh ../DateChart2_v1.4.1.14.xlsm -o out.xlsx

# 產生逾期或 N 天內待辦警示至 Alert 工作表
uv run datechart alert ../DateChart2_v1.4.1.14.xlsm --days 30 -o out.xlsx

# 匯出待辦事項或行事曆 (.ics)
uv run datechart export-ics ../DateChart2_v1.4.1.14.xlsm --mode tasks -o tasks.ics
uv run datechart export-ics ../DateChart2_v1.4.1.14.xlsm --mode calendar -o schedule.ics

# 產生任務或警示通知信草稿 (.eml)
uv run datechart export-eml ../DateChart2_v1.4.1.14.xlsm --row 9 -o ./emls
uv run datechart export-eml ../DateChart2_v1.4.1.14.xlsm --from-alert -o ./emls

# 開啟互動式控制面板（對應原 UserForm2）
uv run datechart menu ../DateChart2_v1.4.1.14.xlsm -o out.xlsx
```

---

## 4. 測試驗證

在 `python/` 目錄執行：

```bash
uv run pytest -v
```

已驗證項目（`6 passed in 0.71s`）：
- `test_load_config_from_sample`
- `test_first_monday_day`
- `test_switch_views_and_redraw`
- `test_refresh_tasks`
- `test_alert_and_exports`
- `test_cli_end_to_end`
