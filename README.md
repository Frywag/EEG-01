# EEG-01 脑机接口辅助沟通产品

## 方案文档

| 文件 | 说明 |
| --- | --- |
| `docs/脑机接口五期产品方案.html` | 产品需求文档（PRD）网页版，单文件，浏览器直接打开；跟随系统明暗主题 |
| `docs/脑机接口五期产品方案.docx` | Word 版，内容与网页版一致，流程图与界面稿为高清图片 |

## 修改与重新生成

两份文档由同一份内容源生成，修改内容时只改 `docs/src/` 下的源文件：

- `content.js`：正文、表格、语料、参考文献（`REFS`，正文用 `[@key]` 引用，编号按首次出现顺序自动生成）
- `figures.js`：全部流程图（SVG）
- `screens.js`：界面设计稿（床旁显示屏、照护端 App、护士站看板，HTML/CSS 绘制）
- `theme.js`：配色与字体

```bash
cd docs/src
node render-figures.js   # 流程图与界面稿 → build/*.png（Word 用）
node build-html.js       # 生成 HTML
node build-docx.js       # 生成 Word
```

依赖：Node.js 18+、`docx`（npm）、`playwright`（含 Chromium）。
