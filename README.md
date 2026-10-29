# EEG-01 脑机接口辅助沟通产品

## 方案汇报 PPT

| 文件 | 说明 |
| --- | --- |
| `docs/脑机接口产品方案.pptx` | 产品方案（13 页）：产品全貌（系统架构图与分期路线），之后按期介绍——第一期：产品架构、硬件需求、使用流程、模型训练与识别流程、判定原理、开发流程；第二期：产品架构、使用流程、任务态检测原理、开发流程；第三期：产品架构与开发 |

图形均为 PowerPoint 原生形状，可直接在 PowerPoint 中修改。上一版五期方案（`脑机接口五期方案.pptx`）保留在 git 历史中；更早的网页版和 Word 版（`docs/脑机接口五期产品方案.html` / `.docx`）仍在目录里，已不再更新。

## 修改与重新生成

修改内容时只改 `docs/src/` 下的源文件：

- `build-pptx.js`：PPT 各页内容与版式，第一期语料排序在文件开头的 `NEEDS`
- `content.js`：五期语料与紧急等级（`PHASES`）、参考文献（`REFS`；正文用 `[@key]` 引用，编号按首次出现顺序自动生成）
- `screens.js`：界面设计稿（床旁显示屏等，HTML/CSS 绘制）
- `icons/`：PPT 用到的图标（Lucide，ISC 许可）
- `theme.js`：配色与字体

```bash
cd docs/src
node render-figures.js   # 图标（及旧版界面稿）→ build/*.png
node build-pptx.js       # 生成 PPT
```

依赖：Node.js 18+、`pptxgenjs`（npm）、`playwright`（含 Chromium）。旧版网页与 Word 仍可用 `node build-html.js`、`node build-docx.js`（需 `docx`）生成。
