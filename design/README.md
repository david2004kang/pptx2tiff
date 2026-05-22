# Claude Design handoff

Design source: https://claude.ai/design/p/4f9368f0-722b-498d-a200-5b0bdfe0b8e9

Captured via browser preview (`preview.png`). Tkinter implementation lives under `pptx2tiff/gui/`.

## Layout

- **上區**：投影片預覽（3 欄縮圖格線、多選、範圍輸入）
- **下左**：輸出設定（尺寸/模式、進階、輸出分頁）
- **下右**：轉檔任務清單（Treeview + 整體進度）
- **底部**：狀態列

## Notes

- 淺色／深色主題：檢視 → 深色主題
- 轉檔引擎尚未連接；按「開始轉檔」會提示 `NotImplementedError`
