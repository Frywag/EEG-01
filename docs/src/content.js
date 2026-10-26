'use strict';
// 方案正文，单一内容源：build-html.js 与 build-docx.js 都从这里取内容。
// 内部讨论稿：只讲设计逻辑与研发路线，不展开功能清单和规范。
// 行内标记：**加粗**  [P0]/[P1]/[P2] = 紧急等级  [@key] = 文献引用  [#id] = 图号引用（编号均自动生成）

const meta = {
  title: '脑机接口辅助沟通系统五期方案',
  shortTitle: '脑机接口沟通五期方案',
  eyebrow: '内部讨论稿',
  subtitle: '设计逻辑与研发路线',
  version: 'v3.0',
  date: '2026 年 10 月',
  stack: 'EEG + 言语想象',
};

// 五期语料及紧急等级
const PHASES = [
  { n: '第一期', items: [['我手脚麻', 'P1'], ['我饿了', 'P2'], ['我头痛', 'P1'], ['快来人！', 'P0']] },
  { n: '第二期', items: [['我要坐起来', 'P2'], ['我想休息了', 'P2'], ['我呼吸困难', 'P0'], ['我很冷', 'P1']] },
  { n: '第三期', items: [['我要吸痰', 'P0'], ['我很痒', 'P1'], ['我想洗澡', 'P2'], ['太吵了', 'P2']] },
  { n: '第四期', items: [['我需要按摩', 'P2'], ['光太刺眼了', 'P2'], ['我拉屎了', 'P1'], ['关一下门', 'P2']] },
  { n: '第五期', items: [['谢谢你来看我', 'P2'], ['我要看电视', 'P2'], ['我肚子疼', 'P1'], ['我要出去透气', 'P2']] },
];

const PLABEL = { P0: '紧急', P1: '不适', P2: '日常' };

// 参考文献（GB/T 7714—2015 格式）。正文用 [@key] 引用，编号按首次出现顺序自动生成。
// 每条均已核对作者、题名、刊名与年份；无法核实的卷期页码一律省略。
const REFS = {
  tenhoorn2016: { text: 'TEN HOORN S, ELBERS P W, GIRBES A R, et al. Communicating with conscious and mechanically ventilated critically ill patients: a systematic review[J]. Critical Care, 2016, 20(1): 333.', doi: '10.1186/s13054-016-1483-2' },
  huggins2011: { text: 'HUGGINS J E, WREN P A, GRUIS K L. What would brain-computer interface users want? Opinions and priorities of potential users with amyotrophic lateral sclerosis[J]. Amyotrophic Lateral Sclerosis, 2011, 12: 318-324.' },
  panachakel2021: { text: 'PANACHAKEL J T, RAMAKRISHNAN A G. Decoding covert speech from EEG: a comprehensive review[J]. Frontiers in Neuroscience, 2021, 15: 642251.', doi: '10.3389/fnins.2021.642251' },
  lopez2022: { text: 'LOPEZ-BERNAL D, BALDERAS D, PONCE P, et al. A state-of-the-art review of EEG-based imagined speech decoding[J]. Frontiers in Human Neuroscience, 2022, 16: 867281.', doi: '10.3389/fnhum.2022.867281' },
  goncharova2003: { text: 'GONCHAROVA I I, MCFARLAND D J, VAUGHAN T M, et al. EMG contamination of EEG: spectral and topographical characteristics[J]. Clinical Neurophysiology, 2003, 114: 1580-1593.' },
  mason2000: { text: 'MASON S G, BIRCH G E. A brain-controlled switch for asynchronous control applications[J]. IEEE Transactions on Biomedical Engineering, 2000, 47(10): 1297-1307.', doi: '10.1109/10.871402' },
  townsend2004: { text: 'TOWNSEND G, GRAIMANN B, PFURTSCHELLER G. Continuous EEG classification during motor imagery: simulation of an asynchronous BCI[J]. IEEE Transactions on Neural Systems and Rehabilitation Engineering, 2004, 12(2): 258-265.', doi: '10.1109/TNSRE.2004.827220' },
  geifman2017: { text: 'GEIFMAN Y, EL-YANIV R. Selective classification for deep neural networks[C]//Advances in Neural Information Processing Systems 30 (NeurIPS 2017). 2017.' },
  scheirer2013: { text: 'SCHEIRER W J, DE REZENDE ROCHA A, SAPKOTA A, et al. Toward open set recognition[J]. IEEE Transactions on Pattern Analysis and Machine Intelligence, 2013, 35(7): 1757-1772.', doi: '10.1109/TPAMI.2012.256' },
  hendrycks2019: { text: 'HENDRYCKS D, MAZEIKA M, DIETTERICH T. Deep anomaly detection with outlier exposure[C]//International Conference on Learning Representations (ICLR 2019). 2019.' },
  lee2020: { text: 'LEE S H, LEE M, LEE S W. Neural decoding of imagined speech and visual imagery as intuitive paradigms for BCI communication[J]. IEEE Transactions on Neural Systems and Rehabilitation Engineering, 2020, 28(12): 2647-2659.', doi: '10.1109/TNSRE.2020.3040289' },
  jeong2022: { text: 'JEONG J H, CHO J H, LEE Y E, et al. 2020 International brain-computer interface competition: a review[J]. Frontiers in Human Neuroscience, 2022, 16: 898300.', doi: '10.3389/fnhum.2022.898300' },
  zhang2024: { text: 'ZHANG Z, DING X, BAO Y, et al. Chisco: an EEG-based BCI dataset for decoding of imagined speech[J]. Scientific Data, 2024, 11: 1265.', doi: '10.1038/s41597-024-04114-1' },
  shenoy2006: { text: 'SHENOY P, KRAULEDAT M, BLANKERTZ B, et al. Towards adaptive classification for BCI[J]. Journal of Neural Engineering, 2006, 3(1): R13-R23.', doi: '10.1088/1741-2560/3/1/R02' },
  kubler2014: { text: 'KÜBLER A, HOLZ E M, RICCIO A, et al. The user-centered design as novel perspective for evaluating the usability of BCI-controlled applications[J]. PLoS ONE, 2014, 9(12): e112392.', doi: '10.1371/journal.pone.0112392' },
  porbadnigk2009: { text: 'PORBADNIGK A, WESTER M, CALLIESS J P, et al. EEG-based speech recognition: impact of temporal effects[C]//Proceedings of the International Conference on Bio-inspired Systems and Signal Processing (BIOSIGNALS 2009). 2009.' },
  barachant2012: { text: 'BARACHANT A, BONNET S, CONGEDO M, et al. Multiclass brain-computer interface classification by Riemannian geometry[J]. IEEE Transactions on Biomedical Engineering, 2012, 59(4): 920-928.' },
  lawhern2018: { text: 'LAWHERN V J, SOLON A J, WAYTOWICH N R, et al. EEGNet: a compact convolutional neural network for EEG-based brain-computer interfaces[J]. Journal of Neural Engineering, 2018, 15(5): 056013.', doi: '10.1088/1741-2552/aace8c' },
  wu2022: { text: 'WU D, XU Y, LU B L. Transfer learning for EEG-based brain-computer interfaces: a review of progress made since 2016[J]. IEEE Transactions on Cognitive and Developmental Systems, 2022, 14(1).', doi: '10.1109/TCDS.2020.3007453' },
  guo2017: { text: 'GUO C, PLEISS G, SUN Y, et al. On calibration of modern neural networks[C]//Proceedings of the 34th International Conference on Machine Learning (PMLR 70). 2017: 1321-1330.' },
  nmpa2024: { text: '国务院. 医疗器械监督管理条例[Z]. 2000 年公布，2020 年 12 月 21 日修订通过（国务院令第 739 号），2024 年 12 月 6 日第二次修订.' },
  nhc2023: { text: '国家卫生健康委, 教育部, 科技部, 等. 涉及人的生命科学和医学研究伦理审查办法: 国卫科教发〔2023〕4 号[Z]. 2023-02-18.' },
  most2024: { text: '科学技术部. 脑机接口研究伦理指引[Z]. 2024-02-02.' },
  pipl2021: { text: '全国人民代表大会常务委员会. 中华人民共和国个人信息保护法[Z]. 2021-08-20.' },
};

const blocks = [
  // ───────────── 概述 ─────────────
  { t: 'h1', no: '', text: '概述', id: 'summary' },
  {
    t: 'p',
    text: '本方案设计一套基于 **EEG + 言语想象** 的辅助沟通系统：使用者在脑中想象说出常用语句（不发声，也不做发音动作），系统从头皮 EEG 中识别是哪一条，通过床旁显示屏和语音说出来，并推送给照护者。面向气管插管、渐冻症（ALS）、脑卒中后构音障碍等意识清醒但无法说话的人。产品分五期，每期 4 条需求语句，五期共用“是 / 否”两条应答语句。',
  },

  // ───────────── 1 设计思路 ─────────────
  { t: 'h1', no: '1', text: '设计思路', id: 'rationale' },
  {
    t: 'p',
    text: '需求是明确的：机械通气患者普遍存在沟通困难，现有辅助沟通工具在 ICU 中却使用不多[@tenhoorn2016]；ALS 潜在使用者对脑机接口有明确需求，同时对准确率和误触发提出了具体要求[@huggins2011]。难点在技术上：EEG 信噪比低，实时可用的言语想象脑机接口仍处于早期阶段[@panachakel2021,lopez2022]。因此方案不追求“想什么都能识别”，而是围绕四条原则设计：',
  },
  {
    t: 'ol',
    items: [
      '**少而准。** 每期只识别 4 条需求语句，因为类别越多，言语想象的识别准确率越低[@lee2020]。',
      '**识别不了也能沟通。** 设“无法确定”出口，转入只问是 / 否的确认模式，由照护者提问兜底。',
      '**宁可不说，不能说错。** 使用者没有进行言语想象时系统保持安静；把握不足时宁可转入确认，也不输出错误语句。',
      '**紧急不漏。** “快来人！”“我呼吸困难”“我要吸痰”单独分级，识别后立即报警。',
    ],
  },
  {
    t: 'p',
    text: '系统由 EEG 采集设备、床旁主机（本地实时识别，不依赖网络）、床旁显示屏和照护端 App 组成。',
  },

  // ───────────── 2 五期语料 ─────────────
  { t: 'h1', no: '2', text: '五期语料', id: 'corpus' },
  {
    t: 'p',
    text: '标签为紧急等级：[P0] 紧急，触发报警；[P1] 身体不适，需尽快处理；[P2] 日常需求。同类研究也以患者沟通短语作为言语想象语料，如 help me、pain、toilet、yes 等[@lee2020,jeong2022]。',
  },
  { t: 'phases' },
  {
    t: 'p',
    text: '“我呼吸困难”“我要吸痰”属于 P0，却分别在第二、三期上线。如果首个落地场景是 ICU 或呼吸科，建议提前到第一期。',
  },

  // ───────────── 3 识别逻辑 ─────────────
  { t: 'h1', no: '3', text: '识别逻辑', id: 'logic' },
  {
    t: 'p',
    text: '每次使用的流程是：佩戴设备 → 信号检查 → 几分钟的快速校准 → 实时沟通。实时沟通时，EEG 按滑动窗口持续送入模型，经过 [#fig2] 所示的三级判定。',
  },
  { t: 'fig', fig: 'fig2', minw: 680, caption: '识别决策流程。' },
  {
    t: 'ol',
    items: [
      '**信号质量门控。** 信号不合格的窗口不参与识别，连续不合格就暂停并提示检查电极。面部肌电即使很弱也能在头皮记录到[@goncharova2003]，不拦住就可能被误识别成语句。',
      '**第一级：任务态 / 空闲态。** 先判断使用者是否在进行言语想象，空闲态什么也不输出；连续多个窗口都判为任务态才往下走。这是异步脑机接口中的空闲态检测问题[@mason2000]。',
      '**第二级：需求类 / 应答类。** 区分使用者想的是需求语句还是“是 / 否”。应答类直接做是 / 否二分类并输出。',
      '**第三级：4+1 分类。** 需求类在本期 4 条语句中识别，另设“无法确定”。确定就输出，P0 同时报警；无法确定就转入确认模式（第 4 节）。',
      '**不应期。** 每次输出后几秒内不再输出，防止同一意图被重复输出；驻留时间加不应期是异步脑机接口抑制误触发的常用做法[@townsend2004]。',
    ],
  },
  { t: 'h2', no: '3.1', text: '“无法确定”如何判定', id: 'reject' },
  {
    t: 'p',
    text: '“无法确定”包含两种情况：想的是 4 条之一但信号不清，或者想的根本不在语料里。两种情况都采不到“标准”样本，所以不单独训练这一类，而是满足任一条件即判为无法确定：',
  },
  {
    t: 'ul',
    items: [
      '最高类别的概率不够高，或前两名差距太小（置信度拒识）[@geifman2017]；',
      '当前 EEG 与语料中任何语句都不像（开集识别）[@scheirer2013]；',
      '用语料外言语想象数据专门训练的“其他”类得分最高[@hendrycks2019]。',
    ],
  },
  {
    t: 'p',
    text: '阈值在“输出准确率”和“无法确定比例”之间权衡[@geifman2017]，原则是宁可多问一句，也不输出错的。P0 语句的阈值单独放低，宁可误报。',
  },

  // ───────────── 4 确认模式 ─────────────
  { t: 'h1', no: '4', text: '确认模式', id: 'confirm' },
  {
    t: 'p',
    text: '确认模式把困难的多分类问题，换成由照护者提问、使用者只答是 / 否的二分类问题（[#fig3]）。',
  },
  { t: 'fig', fig: 'fig3', minw: 680, caption: '确认模式交互时序。' },
  {
    t: 'ul',
    items: [
      '**先问最可能的。** 系统把可能性最高的 2 个候选推给照护者，避免盲猜；都不是时再从大类问到具体。',
      '**问完再锁定作答时间窗。** 照护者问完点击“开始作答”，系统只在随后几秒内识别。知道任务何时开始的同步识别，比随时自主发起的异步识别容易得多[@townsend2004]。',
      '**“否”必须主动作答。** 时间窗内没有检测到作答时提示再问一次，不当作“否”，否则空闲状态会被误判为否定。',
      '**确认结果就是标注数据。** 答“是”的那段 EEG 带上了可信标签，可用于个人模型的持续更新；EEG 跨天不稳定，使用中的自适应更新能明显提升性能[@shenoy2006]。',
    ],
  },

  // ───────────── 5 床旁显示屏 ─────────────
  { t: 'h1', no: '5', text: '床旁显示屏', id: 'display' },
  {
    t: 'p',
    text: '床旁显示屏随识别状态切换，面向使用者，也让床旁的人看清结果。提问、开始作答、解除报警等操作都由照护者在照护端 App 上完成，使用者不需要任何动作。',
  },
  {
    t: 'screens',
    id: 'bedStates',
    caption: '床旁显示屏在四种状态下的内容。',
    items: [
      ['bedIdle', '待机', '提示本期可以说的 4 条语句'],
      ['bedOutput', '识别结果', '大字显示并语音播报'],
      ['bedConfirm', '确认模式', '显示问题，倒计时作答'],
      ['bedAlarm', '紧急报警', '全屏红色，照护者到场确认后解除'],
    ],
  },

  // ───────────── 6 研发路线 ─────────────
  { t: 'h1', no: '6', text: '研发路线', id: 'dev' },
  {
    t: 'ul',
    items: [
      '**平台先行，语料叠加。** 第一期建成采集、实时识别、显示屏、照护端和是 / 否模块；之后每期主要新增 4 条语句的模型。',
      '**先同步，后异步。** 先做“提示后作答”的同步模式验证识别能力，再过渡到使用者随时自主表达[@mason2000,townsend2004]。',
      '**先健康被试，后目标使用者。** 用健康被试打磨范式和算法，但第一期就纳入目标使用者，以他们的实际效果为准[@kubler2014]。',
    ],
  },
  {
    t: 'p',
    text: '每一期按相同的 8 个环节推进，每个阶段末设评审门（[#fig7]）；相邻两期交叠进行（[#fig8]）。',
  },
  { t: 'fig', fig: 'fig7', minw: 680, caption: '单期研发流程。' },
  { t: 'fig', fig: 'fig8', minw: 680, caption: '五期路线图（示意）。' },
  { t: 'h2', no: '6.1', text: '数据与模型要点', id: 'data' },
  {
    t: 'ul',
    items: [
      '**采四类数据：** 需求语句、是 / 否、空闲态（包括交谈、看电视等真实干扰），以及语料外的“其他”。中文可参考 Chisco 言语想象数据集[@zhang2024]。',
      '**随机呈现语句。** 按语句分块采集时，模型会学到时间相关的伪迹而不是语句本身，改为随机呈现后识别率降到随机水平[@porbadnigk2009]。',
      '**不发声、不动嘴。** 言语想象时的轻微发音动作会产生肌电[@goncharova2003]，指导语和对照实验都要控制这一点。',
      '**一个主干，多个输出头。** 三级判定共用特征提取主干，新的一期只增加“4+1”输出头；方法从黎曼几何[@barachant2012]等基线起步，再到 EEGNet[@lawhern2018] 等轻量网络。',
      '**个体化与标定。** 跨被试预训练加个人校准，缩短校准时间[@wu2022]；输出概率先标定（如温度缩放[@guo2017]）再设阈值。',
    ],
  },

  // ───────────── 7 评估重点 ─────────────
  { t: 'h1', no: '7', text: '评估重点', id: 'metrics' },
  {
    t: 'ul',
    items: [
      '**空闲态误触发率**（次 / 小时）是每期发布的硬门槛。ALS 患者调查中，84% 的受访者可接受“待机时误触发不超过每 2–4 小时一次”[@huggins2011]。',
      '**输出准确率**优先于覆盖率，要与“无法确定”比例一起看。同一调查中，84% 的受访者可接受不低于 90% 的识别准确率[@huggins2011]。',
      '**是 / 否准确率**要求最高，它是整个系统的兜底。',
      '**P0 召回率**单独统计；**端到端沟通成功率与耗时**（含确认轮次）最能反映实际价值。',
    ],
  },
  { t: 'p', text: '具体目标值在第一期取得基线数据后确定。' },

  // ───────────── 8 主要风险 ─────────────
  { t: 'h1', no: '8', text: '主要风险', id: 'risk' },
  {
    t: 'ul',
    items: [
      '**识别率达不到预期**[@lopez2022]：每期少量类别、确认模式兜底、同步模式先行、个体化校准。',
      '**跨天、跨人的信号漂移：** 每次使用前快速校准，使用中在线自适应[@shenoy2006,wu2022]。',
      '**模型学到的是伪迹而不是言语想象：** 随机呈现、伪迹检测和对照实验。',
      '**紧急需求漏报：** P0 单独分级、低阈值报警；本系统是辅助沟通工具，不替代医疗监护设备。',
      '**合规：** 尽早开展医疗器械分类界定[@nmpa2024]，研究阶段做伦理审查[@nhc2023,most2024]，EEG 与健康数据按敏感个人信息管理[@pipl2021]。',
    ],
  },

  // ───────────── 参考文献 ─────────────
  { t: 'h1', no: '', text: '参考文献', id: 'references' },
  { t: 'refs' },
];

module.exports = { meta, blocks, PHASES, PLABEL, REFS };
