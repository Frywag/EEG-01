'use strict';
// 产品图（render-images.js）里屏幕界面用的语料；PPT 的语料写在 build-pptx.js 开头
// 第一期 · 生活需求：5 条，使用者想其中一句，解码后按概率取前 3 条再逐条确认
const LIFE = ['我身体不舒服', '我想上厕所', '我渴了', '我饿了', '我要坐起来'];
// 第二期 · 感受表达
const FEELINGS = ['我想吐', '我浑身酸痛', '我身体麻了', '我好冷'];
// 第三期 · 紧急需求：开头各不相同，便于区分
const URGENT = ['快来人！', '喘不上气了', '要吸痰', '好痛！'];
// 界面示例里的一次解码结果（概率，和 LIFE 一一对应）
const DEMO_PROB = [0.06, 0.12, 0.46, 0.27, 0.09];

module.exports = { LIFE, FEELINGS, URGENT, DEMO_PROB };
