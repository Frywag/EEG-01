# EEG-01 脑机接口辅助沟通产品

## 方案汇报 PPT

| 文件 | 说明 |
| --- | --- |
| `docs/脑机接口产品方案.pptx` | 产品方案（10 页）：硬件系统（组成与连接、采集头环、放大器，带产品图和参数要求）→ 运行机制（解码流程、第一期识别与确认流程、特征匹配原理、各模块的算法模型与预测任务）→ 功能 → 分期产品（三期各自的物理模块、运行机制、搭载功能、语料）|

产品图由三维模型渲染（`docs/src/product/scenes.mjs`）；其余图形、文字和参数表均为 PowerPoint 原生对象，可直接修改。之前的 8 页版、按期展开的 13 页版和更早的五期方案（`脑机接口五期方案.pptx`）保留在 git 历史中；更早的网页版和 Word 版（`docs/脑机接口五期产品方案.html` / `.docx`）仍在目录里，已不再更新。

## 产品图

`docs/产品图/` 下是单独输出的图片；`docs/产品图.pptx` 是一页“硬件系统 · 组成与数据流转”（左为使用场景示意图，右为系统连接图：各系统的部件清单，每个传输方向一支箭头，色块标出传什么、怎么传；总控系统分本地解码、云端解码两种方案，云端链路为虚线；版式与主方案一致，可直接复制进主方案）。图片：

| 文件 | 内容 |
| --- | --- |
| `01-整机.png` | 整机：人台戴采集电极帽，面前是平板（移动支架），后方是总控系统（推车式工作站） |
| `02-采集电极帽.png` | 采集电极帽特写：黑色透气网布帽体 + 柔性支架（TPU），低矮圆形电极节点（拉丝金属面、蓝色光圈），后部无线模块，下颌带 |
| `03-采集电极帽-结构标注.png` | 采集电极帽各部分标注（右后侧视角） |
| `04-总控系统.png` | 总控系统：解码主机（工控机）+ 按键操控台 + 一体屏，带电极帽充电支架 |
| `05-总控系统-结构标注.png` | 总控系统各部分标注 |
| `06-数据流转图.png` | 各系统之间传什么、怎么连（云服务器为可选，虚线） |
| `07-佩戴近景.png` | 分块图：假人坐在护理躺椅上戴电极帽，左前方近景，背景轻微虚化 |
| `08-沟通交互屏.png` | 分块图：沟通交互屏（窄边框触摸屏、底部织物音箱条、背部光环、顶部把手），装在落地式多关节摇臂上，白底 |
| `09-使用场景.png` | 分块图：使用场景，假人在病房 / 康复室里看面前摇臂上的交互屏（左后方过肩机位） |
| `10-使用场景示意图-竖版.png` | 外部提供的使用场景示意图，竖版（产品图 PPT 第 1 页左侧用图） |
| `11-使用场景示意图-横版.png` | 外部提供的使用场景示意图，横版（产品图 PPT 第 2 页左侧用图） |

三维模型在 `docs/src/product/devices.mjs`（共用的材质、屏幕界面在 `kit.mjs`，头模的距离函数和曲面转网格在 `sdf.mjs`，假人在 `figure.mjs`，沟通交互屏和摇臂在 `terminal.mjs`，房间、护理躺椅、边桌、绿植在 `room.mjs`，屏幕上的语料在 `corpus.js`），标注图和数据流转图在 `docs/src/render-images.js` 里排版，标注文字在 `product/labels.js`。PPT 由 `build-images-pptx.js` 生成，共两页，左侧分别放竖版、横版使用场景示意图，右侧系统连接图都是 PPT 原生文字、色块和线条，可直接修改。

```bash
cd docs/src
node render-images.js       # 渲染图、标注图、数据流转图 → docs/产品图/，PPT 用图 → build/images/
node build-images-pptx.js   # 生成 docs/产品图.pptx
```

## 修改与重新生成

修改内容时只改 `docs/src/` 下的源文件：

- `build-pptx.js`：PPT 各页内容、参数表与版式；各期语料在文件开头（`LIFE` 生活需求、`FEELINGS` 感受表达、`URGENT` 紧急需求）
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
