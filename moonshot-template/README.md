# Moonshot PPT Template

这是从 [月之暗面.pptx](/E:/Project/实习/PPT/月之暗面.pptx) 抽取规则后，用 `PptxGenJS` 重建的可复用模板工程。

## 目录

- `src/template.js`: 页面模板 API
- `src/build-sample.js`: 读取 `data/source-deck.json` 生成样例 deck
- `scripts/export-png.ps1`: 用 PowerPoint 导出逐页 PNG
- `scripts/compare-renders.py`: 对比原 deck 与样例 deck 的渲染差异

## 使用

```powershell
npm run build
```

生成文件：

- [moonshot-template-sample.pptx](/E:/Project/实习/PPT/moonshot-template/output/moonshot-template-sample.pptx)

做一轮视觉验收：

```powershell
npm run qa
```

如果需要手动查看导出的图片，目录在：

- [render/source](/E:/Project/实习/PPT/moonshot-template/render/source)
- [render/sample](/E:/Project/实习/PPT/moonshot-template/render/sample)
