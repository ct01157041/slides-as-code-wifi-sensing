# Slides as Code — 802.11bf Wi-Fi Sensing

不用 PowerPoint 手刻，整份 16:9 技術簡報以 **pptxgenjs** 程式化產生。

## 內容

- `build_pptx.js` — 整份簡報的程式碼：色彩系統（Midnight Executive palette）、陰影、版面皆以 JavaScript 定義
- `802.11bf_WiFi_Sensing.pptx` — 產出的成品簡報

## 執行

```bash
npm install pptxgenjs
node build_pptx.js
```

## AI 協作方式

讓 AI 閱讀論文（Network as a Sensor）與課程教材萃取重點 → 引導 AI 將內容轉成設計一致的簡報程式碼 → 人工把關技術正確性與視覺品質。「簡報即程式碼」的好處：可版本控制、可快速改版。
