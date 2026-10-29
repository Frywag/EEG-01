# EEG-01 脑机接口辅助沟通产品

## 方案汇报 PPT

| 文件 | 说明 |
| --- | --- |
| `docs/脑机接口产品方案.pptx` | 产品方案（8 页）：硬件系统（组成与连接、采集头环、放大器、PC 端与照护按键，各带产品图和参数要求）→ 运行机制（从脑电采集到结果输出）→ 功能（界面与功能说明）→ 版本规划（V1.0–V3.0 的触发方式与语料变化） |

产品图由三维模型渲染（`docs/src/product/scenes.mjs`）；其余图形、文字和参数表均为 PowerPoint 原生对象，可直接修改。上一版按期展开的 13 页方案和更早的五期方案（`脑机接口五期方案.pptx`）保留在 git 历史中；更早的网页版和 Word 版（`docs/脑机接口五期产品方案.html` / `.docx`）仍在目录里，已不再更新。

## 修改与重新生成

修改内容时只改 `docs/src/` 下的源文件：

- `build-pptx.js`：PPT 各页内容、参数表与版式，第一期语料排序在文件开头的 `NEEDS`
- `product/scenes.mjs`：采集头环、电极单元、放大器、PC 端、照护按键和整机的三维模型（three.js），以及标注点
- `content.js`：五期语料与紧急等级（`PHASES`）、参考文献（`REFS`；正文用 `[@key]` 引用，编号按首次出现顺序自动生成）
- `screens.js`：界面设计稿（床旁显示屏等，HTML/CSS 绘制）
- `icons/`：PPT 用到的图标（Lucide，ISC 许可）
- `theme.js`：配色与字体

```bash
cd docs/src
npm install              # three.js
node render-figures.js   # 图标（及旧版界面稿）→ build/*.png
node render-product.js   # 产品图 → build/product-*.png，标注点位置 → build/product.json
node build-pptx.js       # 生成 PPT
```

依赖：Node.js 18+、`pptxgenjs`（npm）、`playwright`（含 Chromium，用于渲染）、`three`（见 `docs/src/package.json`）。旧版网页与 Word 仍可用 `node build-html.js`、`node build-docx.js`（需 `docx`）生成。
