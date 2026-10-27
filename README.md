# EEG-01 脑机接口辅助沟通产品

## 方案汇报 PPT

| 文件 | 说明 |
| --- | --- |
| `docs/脑机接口五期方案.pptx` | 五期方案汇报稿（11 页）：系统组成、五期语料、第一至五期识别与确认流程、“无法确定”判定、确认模式、床旁显示屏 |

流程图、系统组成图等均为 PowerPoint 原生形状，可直接在 PowerPoint 中修改；床旁显示屏为界面设计稿图片。引用文献的完整条目写在对应页的备注里。

此前的网页版和 Word 版（`docs/脑机接口五期产品方案.html` / `.docx`）不再随 PPT 更新，内容以 PPT 为准。

## 修改与重新生成

修改内容时只改 `docs/src/` 下的源文件：

- `build-pptx.js`：PPT 各页内容与版式（五期流程图按期自动生成，变化处标绿）
- `content.js`：五期语料与紧急等级（`PHASES`）、参考文献（`REFS`；正文用 `[@key]` 引用，编号按首次出现顺序自动生成）
- `screens.js`：界面设计稿（床旁显示屏等，HTML/CSS 绘制）
- `icons/`：系统组成图用到的图标（Lucide，ISC 许可）
- `theme.js`：配色与字体

```bash
cd docs/src
node render-figures.js   # 界面稿与图标 → build/*.png
node build-pptx.js       # 生成 PPT
```

依赖：Node.js 18+、`pptxgenjs`（npm）、`playwright`（含 Chromium）。旧版网页与 Word 仍可用 `node build-html.js`、`node build-docx.js`（需 `docx`）生成。
