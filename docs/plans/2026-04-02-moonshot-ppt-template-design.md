# 月之暗面 PPT 模板设计说明

## 目标

将 [月之暗面.pptx](/E:/Project/实习/PPT/月之暗面.pptx) 提炼为一套可复用的研究类 PPT 模板，并用 `pptx-generator` / `PptxGenJS` 重建一份可编辑样例 deck。模板既要保留原 deck 的视觉语言，也要把用户确认过的规则固化成明确 API，便于后续批量生成同风格报告。

## 核心规则

### 页面骨架

- 封面：主标题、机构署名、日期
- 章节分隔页：左侧大号编号，右侧章节标题
- 正文页：顶部主题标题、页内标题、导语、内容区
- 风险提示页：顶部标题 + 大容器正文

### 特殊规则

- 第 `20` 页风险正文容器样式作为单独规则保留
- 其余不一致样式全部视为人工误差，不纳入模板规范

### 图表规则

- 一个完整图表单元必须包含 `标题 + 图或表 + 数据来源`
- 一页只保留一个 `数据来源`
- 图片、图、表的位置允许灵活，但整体需要视觉平衡

## 模板 API

模板导出以下页面构建函数：

- `createPresentation()`
- `addCoverSlide(pres, config)`
- `addSectionSlide(pres, config)`
- `addContentSlide(pres, config)`
- `addRiskSlide(pres, config)`
- `addClosingSlide(pres, config)`

其中 `addContentSlide()` 接收统一结构：

```js
{
  topTitle,
  pageTitle,
  introText,
  introHeight,
  blocks: [
    { type: "image", caption, x, y, w, h, path },
    { type: "table", caption, x, y, w, h, rows },
    { type: "chart", caption, x, y, w, h, series, categories, chartColors }
  ],
  source
}
```

## 生成策略

1. 读取 `data/source-deck.json`
2. 依据页码判定封面、章节页、风险页、结束页
3. 正文页自动提取：
   - 顶部主题标题
   - 页内标题
   - 导语正文
   - 图/表/图表块
   - 页底数据来源
4. 图表尽可能保持为 PowerPoint 原生可编辑对象
5. 图片和表格保留与原 deck 近似的位置和比例

## 视觉验收

验收分三步：

1. 构建 `output/moonshot-template-sample.pptx`
2. 用 PowerPoint COM 将原 deck 与样例 deck 导出为 PNG
3. 用 `compare-renders.py` 统计逐页差异，辅助人工目检

## 已知限制

- 当前环境里 `skia-canvas` 安装失败，因此没有使用 `calcTextBox()` 做精确文字测量
- 文本框高度采用固定版式 + 内容区首个对象位置推断，优先保证稳定可复用
- 原 deck 里大部分“图”是图片而非原生图表，因此模板只能对原生图表部分做强规范化
