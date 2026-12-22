# DateChart2 Python Port

參考 `DateChart2_v1.4.1.14.xlsm` 的 VBA 巨集邏輯改寫的跨平台 Python 版本（支援 macOS / Linux / Windows，無需啟用 Excel 巨集或 MS Outlook COM）。

## 功能對照

| VBA 模組 | Python 模組 | 功能說明 |
| --- | --- | --- |
| `GB.bas` | `datechart.config` | 讀取 `Config` 工作表參數與欄位常數 |
| `UserForm2.frm` / `Sheet1.cls` / `Sheet5.cls` | `datechart.gantt` | 日/週甘特圖切換、跳至今日年月、重整編號與進度、隱藏/顯示工作表 |
| `SendMailAlert.bas` / `Sheet4.cls` | `datechart.alert` | 產生逾期 (`Delay`) 或 N 天內待辦警示至 `Alert` 工作表 |
| `ExportOutlook.bas` / `SendMail.bas` | `datechart.export` | 匯出 `.ics`（`VTODO` 待辦 / `VEVENT` 行事曆）與 `.eml` 郵件草稿 |
| `UserForm2` UI | `datechart.cli` | CLI 指令與互動式文字選單 (`menu`) |

## 使用方式

```bash
cd python
uv run datechart info ../DateChart2_v1.4.1.14.xlsm
uv run datechart dayview ../DateChart2_v1.4.1.14.xlsm -o out.xlsx
uv run datechart weekview ../DateChart2_v1.4.1.14.xlsm -o out.xlsx
uv run datechart refresh ../DateChart2_v1.4.1.14.xlsm -o out.xlsx
uv run datechart alert ../DateChart2_v1.4.1.14.xlsm --days 30 -o out.xlsx
uv run datechart export-ics ../DateChart2_v1.4.1.14.xlsm --mode calendar -o schedule.ics
uv run datechart export-eml ../DateChart2_v1.4.1.14.xlsm --row 9 -o ./emls
uv run datechart menu ../DateChart2_v1.4.1.14.xlsm -o out.xlsx
```

## 測試

```bash
cd python
uv run pytest
```
