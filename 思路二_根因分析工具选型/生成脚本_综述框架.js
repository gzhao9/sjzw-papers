const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
  AlignmentType, HeadingLevel, BorderStyle, Footer, PageNumber, VerticalAlign,
} = require('docx');

const OUT = process.argv[2];

// ---------- fonts ----------
const SONG = { ascii: 'Times New Roman', hAnsi: 'Times New Roman', eastAsia: '宋体', cs: 'Times New Roman' };
const HEI = { ascii: 'Times New Roman', hAnsi: 'Times New Roman', eastAsia: '黑体', cs: 'Times New Roman' };

// ---------- references ----------
const REFS = {
  zhao2026: 'Zhao H L, Qian W Z, Yin J W, et al. From AIOps pipelines to agentic service operations: a survey of capability, authority, and evidence[EB/OL]. arXiv:2611.21620, 2026.',
  fang2025: 'Fang A Y, Yang H W, Dong H Z, et al. A goal-driven survey on root cause analysis[EB/OL]. arXiv:2510.19593, 2025.',
  bilal2027: 'Bilal M, Crowcroft J, Wang R Z, et al. Large language models for agentic NetOps and AIOps: architectures, evaluation, and safety[J]. Computer Science Review, 2027, 63: 101075.',
  wang2024survey: 'Wang T T, Qi G L. A comprehensive survey on root cause analysis in (micro) services: methodologies, challenges, and trends[EB/OL]. arXiv:2408.00803, 2024.',
  zhang2024llmfm: 'A survey of AIOps for failure management in the era of large language models[EB/OL]. arXiv:2406.11213, 2024. [待核实]',
  liu2026joca: '刘轩昊, 杨茹岚, 朱乐天, 等. 大语言模型协同的网络运维综述[J]. 计算机应用, 2026. [待核实]',
  tran2026: 'Tran H, Ha H, Dang T, et al. CloudIR-Bench: a benchmark for root cause analysis and mitigation of cloud incidents[C]//Proceedings of the 33rd Asia-Pacific Software Engineering Conference. 2026. arXiv:2610.29185.',
  dogga2023: 'Dogga P, Bansal C, Costleigh R, et al. AutoARTS: taxonomy, insights and tools for root cause labelling of incidents in Microsoft Azure[C]//Proceedings of the 2023 USENIX Annual Technical Conference. 2023. [待核实]',
  liu2019: 'Liu H, et al. What bugs cause production cloud incidents?[C]//Proceedings of the Workshop on Hot Topics in Operating Systems. 2019. [待核实]',
  ghosh2022: 'Ghosh S, et al. How to fight production incidents? An empirical study on a large-scale cloud service[C]//Proceedings of the ACM Symposium on Cloud Computing. 2022. [待核实]',
  pham2025rcaeval: 'Pham L, et al. RCAEval: a benchmark for root cause analysis of microservice systems with telemetry data[C]//Companion Proceedings of the ACM Web Conference 2025. 2025. DOI: 10.1145/3701716.3715290. [待核实]',
  xu2025openrca: 'Xu J J, et al. OpenRCA: can large language models locate the root cause of software failures?[C]//Proceedings of the 13th International Conference on Learning Representations. 2025. [待核实]',
  bi2026: 'Bi T Z, Zhang X, Li J L, et al. Free to look, free to reason: simple LLM harnesses outdiagnose hand-crafted root cause analysis agents[EB/OL]. arXiv:2610.35767, 2026.',
  wang2026cob: 'Wang Y L, Yu G B, et al. Cloud-OpsBench: a reproducible benchmark for agentic root cause analysis in cloud systems[EB/OL]. arXiv:2603.00468, 2026.',
  pyrca: 'PyRCA: a library for metric-based root cause analysis[EB/OL]. arXiv:2306.11417, 2023. [待核实]',
  holmesgpt: 'HolmesGPT Project. HolmesGPT[EB/OL]. (2026-12-02). https://github.com/HolmesGPT/holmesgpt.',
  k8sgpt: 'K8sGPT Project. K8sGPT[EB/OL]. (2026-12-02). https://github.com/k8sgpt-ai/k8sgpt.',
  avizienis2004: 'Avizienis A, Laprie J C, Randell B, et al. Basic concepts and taxonomy of dependable and secure computing[J]. IEEE Transactions on Dependable and Secure Computing, 2004, 1(1): 11-33.',
  pei2025foa: 'Pei C H, et al. Flow-of-Action: SOP enhanced LLM-based multi-agent system for root cause analysis[C]//Companion Proceedings of the ACM Web Conference 2025. 2025. [待核实]',
  wang2024rcagent: 'Wang Z F, et al. RCAgent: cloud root cause analysis by autonomous agents with tool-augmented large language models[C]//Proceedings of the 33rd ACM International Conference on Information and Knowledge Management. 2024. [待核实]',
  chen2024rcacopilot: 'Chen Y F, et al. Automatic root cause analysis via large language models for cloud incidents[C]//Proceedings of the 19th European Conference on Computer Systems. 2024. [待核实]',
  zhang2024mabc: 'Zhang W, et al. mABC: multi-agent blockchain-inspired collaboration for root cause analysis in micro-services architecture[EB/OL]. 2024. [待核实]',
  evirca: 'EviRCA: decoupling evidence extraction from reasoning for microservice root cause analysis[EB/OL]. arXiv:2609.19825, 2026. [待核实]',
  opsharness: 'From general agents to RCA experts: a self-evolving harness for root cause analysis[EB/OL]. arXiv:2608.25661, 2026. [待核实]',
  openrca2: 'OpenRCA 2.0: from outcome labels to causal process supervision[EB/OL]. arXiv:2606.27154, 2026. [待核实]',
  cai2026: 'A multi-dataset benchmark for evaluating LLM agents in microservice failure diagnosis[EB/OL]. arXiv:2606.29193, 2026. [待核实]',
  jha2025itbench: 'Jha S, et al. ITBench: evaluating AI agents across diverse real-world IT automation tasks[C]//Proceedings of the 42nd International Conference on Machine Learning. 2025. [待核实]',
  chen2025aiopslab: 'Chen Y, et al. AIOpsLab: a holistic framework to evaluate AI agents for enabling autonomous clouds[C]//Proceedings of Machine Learning and Systems. 2025. [待核实]',
  pham2024baro: 'Pham L, Ha H, Zhang H Y. BARO: robust root cause analysis for microservices via multivariate Bayesian online change point detection[C]//Proceedings of the ACM on Software Engineering (FSE). 2024. [待核实]',
  li2022circa: 'Li M J, et al. Causal inference-based root cause analysis for online service systems with intervention recognition[C]//Proceedings of the 28th ACM SIGKDD Conference on Knowledge Discovery and Data Mining. 2022. [待核实]',
  ikram2022rcd: 'Ikram A, et al. Root cause analysis of failures in microservices through causal discovery[C]//Advances in Neural Information Processing Systems. 2022. [待核实]',
  whyfail: 'Why do AI agents systematically fail at cloud root cause analysis?[EB/OL]. arXiv:2602.09937, 2026. [待核实]',
  r2act: 'Can LLMs really recover microservice failures?[EB/OL]. arXiv:2607.04623, 2026. [待核实]',
  starops: '阿里云. STAROps 产品概述[EB/OL]. (2026-12-02). https://help.aliyun.com/zh/starops/product-overview/.',
  datadog: 'Datadog. Bits AI SRE[EB/OL]. (2026-12-02). https://www.datadoghq.com/product/bits-ai-sre.',
  dynatrace: 'Dynatrace. Davis AI[EB/OL]. [待核实]',
  azuresre: 'Microsoft. Azure SRE Agent[EB/OL]. [待核实]',
  resolveai: 'Resolve AI. Resolve AI[EB/OL]. [待核实]',
  tracerca: 'Li Z Y, et al. Practical root cause localization for microservice systems via trace analysis[C]//Proceedings of the IEEE/ACM International Symposium on Quality of Service. 2021. [待核实]',
  microrank: 'Yu G B, et al. MicroRank: end-to-end latency issue localization with extended spectrum analysis in microservice environments[C]//Proceedings of the Web Conference 2021. 2021. [待核实]',
  eadro: 'Lee C, et al. Eadro: an end-to-end troubleshooting framework for microservices on multi-source data[C]//Proceedings of the 45th International Conference on Software Engineering. 2023. [待核实]',
  nezha: 'Yu G B, et al. Nezha: interpretable fine-grained root causes analysis for microservices on multi-modal observability data[C]//Proceedings of the 31st ACM Joint European Software Engineering Conference and Symposium on the Foundations of Software Engineering. 2023. [待核实]',
  oppenheimer2003: 'Oppenheimer D, Ganapathi A, Patterson D A. Why do Internet services fail, and what can be done about it?[C]//Proceedings of the 4th USENIX Symposium on Internet Technologies and Systems. 2003. [待核实]',
  gray1986: 'Gray J. Why do computers stop and what can be done about it?[R]. Cupertino: Tandem Computers, 1986. [待核实]',
};

const order = [];
function citeNums(keys) {
  const nums = keys.map(k => {
    if (!REFS[k]) throw new Error('missing ref ' + k);
    let i = order.indexOf(k);
    if (i < 0) { order.push(k); i = order.length - 1; }
    return i + 1;
  }).sort((a, b) => a - b);
  const parts = [];
  let s = 0;
  while (s < nums.length) {
    let e = s;
    while (e + 1 < nums.length && nums[e + 1] === nums[e] + 1) e++;
    if (e - s >= 2) parts.push(nums[s] + '-' + nums[e]);
    else for (let j = s; j <= e; j++) parts.push(String(nums[j]));
    s = e + 1;
  }
  return '[' + parts.join(',') + ']';
}

// ---------- run builder: markers highlighted, citations superscript ----------
function runs(text, o = {}) {
  const size = o.size || 21;
  const font = o.font || SONG;
  const bold = !!o.bold;
  const pre = text.replace(/\[@([^\]]+)\]/g, (_, ks) => '⟦' + citeNums(ks.split(',').map(s => s.trim().replace(/^@/, ''))) + '⟧');
  const re = /(\[(?:待实验|待定|待核实)\])|⟦([^⟧]+)⟧/g;
  const out = [];
  let last = 0, m;
  while ((m = re.exec(pre))) {
    if (m.index > last) out.push(new TextRun({ text: pre.slice(last, m.index), font, size, bold }));
    if (m[1]) out.push(new TextRun({ text: m[1], font, size, bold, highlight: 'yellow' }));
    else out.push(new TextRun({ text: m[2], font, size, bold, superScript: true }));
    last = re.lastIndex;
  }
  if (last < pre.length) out.push(new TextRun({ text: pre.slice(last), font, size, bold }));
  return out;
}

// ---------- block helpers ----------
const children = [];
const P = (t) => children.push(new Paragraph({
  children: runs(t), alignment: AlignmentType.JUSTIFIED,
  indent: { firstLine: 420 }, spacing: { line: 320, before: 0, after: 0 },
}));
const H1 = (t) => children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: runs(t, { font: HEI, size: 28 }) }));
const H2 = (t) => children.push(new Paragraph({ heading: HeadingLevel.HEADING_2, children: runs(t, { font: HEI, size: 24 }) }));
const CENTER = (t, o = {}) => children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: o.before || 0, after: o.after || 0 }, children: runs(t, o) }));
const LABELED = (label, t, o = {}) => children.push(new Paragraph({
  alignment: AlignmentType.JUSTIFIED, spacing: { before: 60, after: 60, line: 300 },
  children: [new TextRun({ text: label, font: o.labelFont || HEI, size: o.size || 18, bold: true }), ...runs(t, { size: o.size || 18, font: o.font || SONG })],
}));
const FIG = (caption) => {
  children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 0 }, children: runs('[待定]', { size: 18 }) }));
  children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 120 }, children: runs(caption, { font: HEI, size: 18 }) }));
};

const TABLE_W = 9638;
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const THICK = { style: BorderStyle.SINGLE, size: 12, color: '000000' };
const THIN = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
function TABLE(caption, headers, rows, widths, note) {
  const sum = widths.reduce((a, b) => a + b, 0);
  const w = widths.map(x => Math.round(x * TABLE_W / sum));
  w[w.length - 1] += TABLE_W - w.reduce((a, b) => a + b, 0);
  children.push(new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 160, after: 60 }, children: runs(caption, { font: HEI, size: 18 }) }));
  const mkCell = (t, i, isHead, isLast) => new TableCell({
    width: { size: w[i], type: WidthType.DXA },
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 30, bottom: 30, left: 60, right: 60 },
    borders: {
      top: isHead ? THICK : NONE,
      bottom: isHead ? THIN : (isLast ? THICK : NONE),
      left: NONE, right: NONE,
    },
    children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { line: 260 }, children: runs(t, { size: 17, font: isHead ? HEI : SONG }) })],
  });
  const trs = [new TableRow({ tableHeader: true, children: headers.map((h, i) => mkCell(h, i, true, false)) })];
  rows.forEach((r, ri) => trs.push(new TableRow({ children: r.map((c, i) => mkCell(c, i, false, ri === rows.length - 1)) })));
  children.push(new Table({
    width: { size: TABLE_W, type: WidthType.DXA }, columnWidths: w,
    borders: { top: THICK, bottom: THICK, left: NONE, right: NONE, insideHorizontal: NONE, insideVertical: NONE },
    rows: trs,
  }));
  if (note) children.push(new Paragraph({ spacing: { before: 40, after: 120 }, children: runs(note, { size: 17 }) }));
  else children.push(new Paragraph({ spacing: { after: 120 }, children: [] }));
}

// =====================================================================
// 前置部分
// =====================================================================
CENTER('运维故障类型与根因分析工具综述[待定]', { font: HEI, size: 36, before: 0, after: 200 });
CENTER('[待定]', { size: 21, after: 60 });
CENTER('[待定]', { size: 18, after: 200 });

LABELED('摘　要：', '微服务与云原生架构使一次故障可以沿服务调用关系迅速扩散，定位根因所需的时间直接决定了故障的影响范围和恢复成本。近年来，统计与因果算法、多源数据融合方法、大语言模型智能体以及开源和商业运维工具相继出现，已有综述多按技术路线、数据模态或智能体能力组织，较少回答运维团队最关心的问题：生产中常见的故障有哪些，定位它们需要什么数据，现有工具能覆盖哪些。本文检索了 2020 年至 2026 年的[待定]篇文献，将运维故障按根因所在位置分为资源、网络、代码与软件、配置与变更、依赖、基础设施与平台、负载与请求 7 类，汇总了工业界故障研究中各类故障的占比，建立了故障类型与指标、日志、调用链、平台事件和变更记录之间的对应关系；在此基础上，按输入数据、覆盖的故障类型、操作权限和效果证据比较了五类根因分析工具，并统计了[待定]个公开数据集的故障类型分布。分析表明，[待定]。最后讨论了故障覆盖、数据条件、评测真实性、自动处置和工程工具评测等方面的研究方向。');
LABELED('关键词：', '根因分析；智能运维；故障类型；微服务；大语言模型');
LABELED('文献标志码：', 'A　　中图分类号：TP311[待定]　　doi：[待定]');
LABELED('基金项目：', '[待定]');
LABELED('作者简介：', '[待定]');
CENTER('A Survey of Operational Fault Types and Root Cause Analysis Tools[待定]', { font: SONG, size: 28, bold: true, before: 240, after: 120 });
LABELED('Abstract: ', '[待定]', { labelFont: SONG });
LABELED('Key words: ', 'root cause analysis; AIOps; fault type; microservice; large language model', { labelFont: SONG });

// =====================================================================
// 1 引言
// =====================================================================
H1('1　引言');
P('在线服务的可用性直接关系到业务收入和用户体验。服务发生故障后，从发现异常到恢复的过程中，有相当一部分时间花在弄清故障从哪里开始[@ghosh2022][待核实]。微服务和云原生架构让这一步更加困难：一次用户请求要经过多个服务，以常用的基准系统 Train Ticket 为例，它包含 64 个服务[@pham2025rcaeval]，其中任何一个服务、容器、节点或者一次配置变更出了问题，异常都会沿调用关系向上游扩散，告警往往出现在离根因很远的地方。定位越慢，受影响的用户越多，参与排查的人员也越多，一次严重故障造成的损失可达[待核实]。');
P('围绕这一问题，根因分析研究在近几年迅速增长。早期方法基于统计和因果推断，从监控指标中找出最先发生变化或在因果关系上最靠前的组件[@li2022circa,@ikram2022rcd,@pham2024baro]；随后出现了融合指标、日志和调用链的多源数据方法[@eadro,@nezha]；大语言模型出现后，研究者让模型阅读告警和日志、调用工具查询数据，形成了一批根因分析智能体[@chen2024rcacopilot,@wang2024rcagent,@pei2025foa,@xu2025openrca]。工程界也推出了开源工具，如 CNCF 沙箱项目 HolmesGPT 和 K8sGPT[@holmesgpt,@k8sgpt]，多家监控厂商和云厂商则推出了商业产品[@datadog,@starops]。这些方法在公开基准上的效果差异很大：在 OpenRCA 上，原论文报告的最好结果只有 11.34%[@xu2025openrca]；在汇集 8 个公开数据集的 90 个案例上，不规定调用顺序的简单大模型框架首位命中率为 65%～77%，已发表的根因分析智能体为 16%～53%，传统方法为 6%～39%[@bi2026]。');
P('工具越来越多，运维团队在引入根因分析能力时反而更难判断该用什么。这一判断主要取决于团队遇到的是什么故障、手里有什么数据，已有综述却大多不从这两点出发。Wang 等[@wang2024survey]按指标、调用链、日志和多模态数据组织方法；Fang 等[@fang2025]按多源数据关联、鲁棒性、实时性、可解释性等 7 个目标梳理了 135 篇文献；Zhao 等[@zhao2026]和 Bilal 等[@bilal2027]关注智能体的能力、操作权限和安全保障。这些综述都没有系统归纳生产环境中的故障类型及其占比。Fang 等统计了研究中所用根因的类别，得出的结论恰恰是资源类故障被过度研究[@fang2025]；对于 HolmesGPT、K8sGPT 这类工程工具，Zhao 等只指出它们反映了实际需求但缺少可比的效果评测[@zhao2026]，没有说明它们需要什么数据、能覆盖哪些故障。中文文献中，相关综述集中在网络运维[@liu2026joca]，尚未见到专门讨论运维根因分析中故障、数据与工具关系的综述[待核实]。表 1 列出了本文与已有综述的对比。');
TABLE('表 1　本文与已有综述的对比',
  ['综述', '年份', '组织方式', '故障类型归纳', '工程与商业工具', '数据集整理'],
  [
    ['Wang 等[@wang2024survey]', '2024', '按数据源', '仅列举公开故障事件', '无', '无'],
    ['Zhang 等[@zhang2024llmfm]', '2024', '故障管理全流程', '[待核实]', '[待核实]', '[待核实]'],
    ['Fang 等[@fang2025]', '2025', '按 7 个目标', '统计研究中所用根因的类别', '仅学术代码', '有'],
    ['Zhao 等[@zhao2026]', '2026', '能力、权限与证据', '无', '仅提及', '有'],
    ['Bilal 等[@bilal2027]', '2027', '能力与安全保障', '无', '无', '部分'],
    ['刘轩昊等[@liu2026joca]', '2026', '网络运维环节', '无', '无', '无'],
    ['本文', '—', '故障类型—数据—工具', '分层分类并汇总生产占比', '五类工具统一比较', '有，含故障类型分布'],
  ],
  [1.5, 0.6, 1.3, 1.6, 1.2, 1.2]);
P('针对上述不足，本文以故障类型为线索，回答三个问题：运维中常见的故障有哪些类型，定位每类故障需要什么数据，现有根因分析工具和评测数据集各覆盖了其中哪些。本文将运维故障按根因所在位置分为 7 类，并汇总工业界故障研究中的占比；建立故障类型与指标、日志、调用链、平台事件、变更记录之间的对应关系；把统计与因果算法、多源数据融合方法、大模型智能体、开源运维工具和商业产品放在同一框架下，按输入数据、覆盖的故障类型、操作权限和效果证据进行比较；统计公开数据集的故障类型分布，分析其与生产故障分布之间的偏差。');
P('本文其余部分安排如下：第 2 节说明文献检索方法；第 3 节给出基本概念和问题定义；第 4 节归纳运维故障类型；第 5 节分析故障类型与所需数据的对应关系；第 6 节比较各类根因分析工具；第 7 节梳理评测数据集与基准；第 8 节讨论挑战与研究方向；第 9 节总结全文。');

// =====================================================================
// 2 文献检索方法
// =====================================================================
H1('2　文献检索方法');
H2('2.1　检索源与检索词');
P('英文文献检索 arXiv、DBLP、ACM Digital Library、IEEE Xplore 和 USENIX 会议论文集，中文文献检索中国知网和万方数据。时间范围为 2020 年 1 月至 2026 年 11 月，故障分类和可信计算领域的奠基性文献另行保留[@avizienis2004,@gray1986,@oppenheimer2003]。英文检索词由三组组合而成：系统类（microservice、cloud、Kubernetes）、任务类（root cause analysis、fault localization、failure diagnosis、incident）和方法类（AIOps、causal、large language model、agent）；中文检索词为“根因分析”“故障定位”“故障诊断”“智能运维”“微服务”“大语言模型”“智能体”的组合。在此基础上，对表 1 所列综述的参考文献做了向前和向后追溯。');
H2('2.2　纳入与排除标准');
P('纳入的文献需针对服务系统（云服务、微服务或容器平台）中的故障，并至少提供以下内容之一：根因分析方法、可运行的工具、评测数据集或基准、生产故障的统计分析。只讨论通用异常检测而不涉及故障定位的文献不纳入。工程工具和商业产品通常没有对应的学术论文，本文只采用其官方文档和代码仓库中的功能说明；厂商发布的准确率等效果数据单独标注为厂商自报，不与公开基准上的结果直接比较。');
H2('2.3　检索结果');
P('检索共得到[待定]条记录，去重后[待定]条，经标题和摘要筛选保留[待定]条，经全文阅读最终纳入[待定]篇，其中英文文献[待定]篇、中文文献[待定]篇，工具与产品文档[待定]份。筛选过程见图 1，纳入文献的年度分布见图 2。');
FIG('图 1　文献检索与筛选流程');
FIG('图 2　纳入文献的年度分布');

// =====================================================================
// 3 基本概念与问题定义
// =====================================================================
H1('3　基本概念与问题定义');
H2('3.1　故障、错误与失效');
P('本文沿用可信计算领域的经典定义[@avizienis2004]：故障（fault）是导致错误的原因，错误（error）是系统状态中偏离正确的部分，失效（failure）是系统对外提供的服务偏离了规定。运维中所说的“故障”通常指用户可感知的失效或其前兆。告警看到的是症状，根因则是故障传播链上最早出现、且运维人员能够对其采取行动的条件[@zhao2026]。例如，一次发布引入了不受限制的缓存，导致内存增长和垃圾回收停顿，调用随之超时并触发重试，最终表现为支付服务违反服务等级目标，此时根因是这次发布，而不是告警所在的服务[@zhao2026]。');
H2('3.2　根因分析的问题定义');
P('根因分析的输入是一段时间窗口内的观测数据和一组候选对象。观测数据通常包括指标、日志、调用链、平台事件以及变更与配置记录；候选对象可以是服务、容器实例、节点，也可以细化到具体指标或代码位置。输出是按可能性排序的根因候选列表，部分研究进一步要求给出从根因到症状的传播路径[@fang2025,@openrca2]。评价时最常用的指标是前 k 位准确率 AC@k，即真实根因出现在前 k 个候选中的比例，以及其平均值 Avg@k[@pham2025rcaeval]；面向大模型方法的研究也采用首位命中率[@bi2026]和传播路径评分[@openrca2]。不同工具输出的候选个数不同，k 大于 1 时的 AC@k 不一定可比[@bi2026]。');
H2('3.3　根因分析在故障处理流程中的位置');
P('根因分析处在故障处理流程的中段。Zhao 等[@zhao2026]把这一流程分为检测、分诊、定位、诊断、处置和复盘 6 个阶段：检测发现异常，分诊把告警聚合为事件并分派给责任团队，定位找出出问题的组件，诊断解释为什么出问题，处置执行恢复操作，复盘沉淀经验。本文讨论的根因分析覆盖定位和诊断两个阶段，处置只在第 8 节作为研究方向讨论。图 3 给出了这一流程及各阶段使用的数据。');
FIG('图 3　故障处理流程与根因分析的位置');

// =====================================================================
// 4 运维中常见的故障类型
// =====================================================================
H1('4　运维中常见的故障类型');
H2('4.1　分类依据');
P('故障可以按表现分类，也可以按根因所在位置分类。按表现分类（如时延升高、错误率升高、服务不可用）便于配置告警，但同一种表现可能来自完全不同的根因；运维团队选择工具和准备数据时，关心的是根因落在哪一层。本文因此按根因所在位置分类，参考 Fang 等对研究中所用根因的划分[@fang2025]和 CloudIR-Bench 对真实事故报告的类别描述[@tran2026]，将运维故障分为 7 类，见表 2。');
TABLE('表 2　运维故障分类',
  ['故障类别', '主要故障', '典型表现', '公开数据集中的例子'],
  [
    ['资源类', 'CPU 争用，内存泄漏与耗尽，磁盘 IO 阻塞与空间耗尽，文件句柄耗尽', '时延升高，进程因内存不足被重启，请求超时', 'RCAEval 的 CPU、MEM、DISK 故障'],
    ['网络类', '延迟，丢包，网络分区，DNS 解析失败，连接耗尽', '调用超时，重试激增', 'RCAEval 的 DELAY、LOSS、SOCKET 故障[待核实]'],
    ['代码与软件类', '代码缺陷，未处理的异常，性能退化', '错误率上升，异常日志增多', 'RCAEval RE3 的代码级故障'],
    ['配置与变更类', '错误配置，版本不兼容，发布引入的缺陷', '变更后错误率或时延突变', '[待核实]'],
    ['依赖类', '数据库慢查询，缓存失效，消息队列积压，第三方服务故障', '下游超时向上游传播', '[待核实]'],
    ['基础设施与平台类', '节点宕机，硬件故障，容器调度失败，探针失败，镜像拉取失败，配额不足', 'Pod 反复重启，服务不可用', 'Cloud-OpsBench[待核实]'],
    ['负载与请求类', '流量突增，异常或畸形请求', '资源饱和，局部功能出错', '[待核实]'],
  ],
  [1.2, 2.6, 1.9, 1.9]);
H2('4.2　各类故障的特点');
P('资源类和网络类故障是目前研究最多的两类。资源类故障指 CPU、内存、磁盘、文件句柄等资源的争用或耗尽，常见表现是时延升高、进程因内存不足被重启；网络类故障包括延迟、丢包、分区和 DNS 解析失败，表现为调用超时和重试激增。这两类故障容易用混沌工程工具注入，也容易在指标上留下痕迹，公开数据集中的故障大多属于这两类（见第 7 节）。');
P('代码与软件类、配置与变更类故障在研究中出现得较少，在生产中却是重要来源[@liu2019,@dogga2023][待核实]。代码缺陷、未处理的异常和性能退化往往只在特定请求下触发，指标上的变化不明显，需要借助日志、调用链甚至代码本身才能定位。配置错误、版本不兼容和发布引入的缺陷则与变更时间点高度相关，变更记录是最直接的线索。Wang 等整理的 2021—2024 年公开故障事件中，原因就包括配置错误、版本不兼容、服务器配置变更和接口变更[@wang2024survey]。');
P('依赖类故障的根因在被调用的下游，包括数据库慢查询、缓存失效、消息队列积压和第三方云服务故障。异常沿调用链向上游传播后，上游服务的指标往往比真正的根因更显眼，这是此类故障的主要难点。基础设施与平台类故障发生在节点、硬件和容器编排层，例如节点宕机、Pod 调度失败、健康探针失败、镜像拉取失败和资源配额不足[@zhao2026]，这些问题在 Kubernetes 的对象状态和事件中通常有直接记录。负载与请求类故障由流量突增或异常请求引起，系统本身未必存在缺陷，但资源被耗尽或局部功能出错，此时需要区分触发因素与根因[@fang2025]。');
H2('4.3　生产环境中的故障分布');
P('表 3 汇总了对生产故障的统计研究。Microsoft 对 Azure 事故的分析提出了根因贡献因素的分层分类[@dogga2023]，对高严重度云事故的研究发现软件缺陷是主要来源之一[@liu2019]，更早的研究也指出软件故障和运维人员的操作是服务中断的重要原因[@gray1986,@oppenheimer2003]。CloudIR-Bench 收集了 Azure、Google Cloud、Google Workspace、Atlassian 和 GitHub 公开发布的 950 份事故报告，其类别包括配置错误、服务依赖、级联故障、资源耗尽、软件缺陷和基础设施问题[@tran2026]，但原文没有给出各类占比[待定]。综合这些研究，生产故障中各类所占比例为[待核实]。');
TABLE('表 3　生产故障与研究中所用故障的统计',
  ['研究', '对象与样本', '分类方式', '主要发现'],
  [
    ['Dogga 等[@dogga2023]', 'Microsoft Azure 事故，[待核实]', '根因贡献因素的分层分类', '[待核实]'],
    ['Liu 等[@liu2019]', 'Azure 高严重度事故，[待核实]', '引发事故的软件缺陷类型', '软件缺陷是主要来源之一[待核实]'],
    ['Ghosh 等[@ghosh2022]', '大型云服务事故，[待核实]', '检测、定位、缓解各阶段', '[待核实]'],
    ['Tran 等[@tran2026]', '5 个云系统公开事故报告 950 份（Atlassian 429，Google Cloud 176，GitHub 144，Azure 120，Google Workspace 81）', '配置错误、服务依赖、级联故障、资源耗尽、软件缺陷、基础设施', '原文未给出各类占比[待定]'],
    ['Fang 等[@fang2025]', '135 篇根因分析论文中所用的根因', '资源、代码、配置、用户请求、基础设施依赖、服务依赖', '资源类约 56.9%，代码类约 8.5%，配置类约 6.2%，用户请求类约 4.2%[待核实]'],
  ],
  [1.3, 2.4, 2.0, 2.0]);
H2('4.4　研究与生产之间的偏差');
P('与生产故障相比，研究中使用的故障明显偏向资源类。Fang 等对 135 篇根因分析论文的统计显示，资源类根因约占 56.9%，代码类约占 8.5%，配置类约占 6.2%，用户请求类约占 4.2%[@fang2025][待核实]。公开数据集也有同样的倾向：RCAEval 的 735 个案例中，RE1 和 RE2 的 645 例均为 CPU、内存、磁盘、延迟、丢包和 socket 等资源与网络类故障，代码级故障只有 RE3 的 90 例，约占 12.2%[@pham2025rcaeval]。在公开基准上表现好的工具，未必能处理生产中常见的代码、配置和变更类故障。');

// =====================================================================
// 5 故障类型与所需数据
// =====================================================================
H1('5　故障类型与所需数据');
H2('5.1　五类观测数据');
P('根因分析使用的观测数据可分为五类。指标是按固定间隔采集的数值时间序列，如 CPU 使用率、请求时延和错误率，覆盖面最广，采集成本最低；日志是程序输出的文本记录，携带错误信息和执行上下文；调用链记录一次请求在各服务之间的调用顺序和耗时，是判断异常传播方向的主要依据；平台事件指容器编排平台记录的对象状态变化，如 Pod 重启和调度失败；变更与配置记录包括发布、配置修改和扩缩容操作的时间与内容。各类数据的采集成本和普及程度不同，相当多的团队只具备指标数据[待核实]。');
H2('5.2　故障类型与数据的对应关系');
P('表 4 给出了各类故障与所需数据的对应关系。资源类故障在指标上一般有明显表现，仅靠指标即可定位：在 RCAEval 的 Train Ticket 数据上，只使用指标的 BARO 对磁盘和内存故障的 Avg@5 分别为 1.00 和 0.99[@pham2025rcaeval]。网络延迟和丢包在指标上的表现较弱，同一方法在这两类故障上的 Avg@5 只有 0.63 和 0.64[@pham2025rcaeval]，借助调用链判断哪一段调用变慢更为直接[待核实]。代码与软件类故障需要日志中的异常信息和调用链中的出错位置，要精确到代码则还需要代码和提交记录；配置与变更类故障最直接的证据是变更记录，把异常起始时间与变更时间对齐往往就能缩小排查范围[待核实]。依赖类故障需要调用链判断传播方向，也需要数据库、缓存等中间件自身的指标；基础设施与平台类故障主要依靠节点指标和平台事件。');
TABLE('表 4　故障类型与所需数据的对应关系',
  ['故障类别', '指标', '日志', '调用链', '平台事件', '变更与配置记录', '代码'],
  [
    ['资源类', '●', '○', '○', '○', '—', '—'],
    ['网络类', '●', '○', '●', '○', '—', '—'],
    ['代码与软件类', '○', '●', '●', '—', '○', '●'],
    ['配置与变更类', '○', '●', '○', '○', '●', '○'],
    ['依赖类', '●', '●', '●', '—', '—', '—'],
    ['基础设施与平台类', '●', '○', '—', '●', '○', '—'],
    ['负载与请求类', '●', '○', '●', '—', '—', '—'],
  ],
  [1.8, 0.9, 0.9, 0.9, 1.0, 1.4, 0.9],
  '注：●表示主要依据，○表示辅助依据，—表示一般不需要。对应关系依据文献归纳[待核实]。');
P('数据种类更多并不总是让诊断更容易。Bi 等在 90 个案例上的评测中，同时具备指标、日志、调用链和事件四类数据的 17 个案例，反而是简单大模型框架表现最差的一组[@bi2026]。数据的作用取决于故障类型以及工具能否读懂这些数据，这也是第 6 节按输入数据比较工具的原因。');
H2('5.3　监控数据自身的缺陷');
P('根因分析的效果还受到数据质量的限制。数据缺失、采样间隔过粗、各数据源时钟不同步、日志格式随版本变化，都可能让根因从证据中消失[@fang2025]。即便在整理过的公开数据集中，这类问题也不少见：Bi 等在全文筛选 542 个候选案例时，有 69 例因故障前的基线时段不干净、56 例因遥测数据中看不到故障迹象而被排除[@bi2026]。对 OpenRCA 失败案例的分析也表明，在部分网络类故障中，失败的主要原因是证据中根本没有真正的根因组件[@evirca][待核实]。');

// =====================================================================
// 6 根因分析工具
// =====================================================================
H1('6　根因分析工具');
P('本节按技术路线和交付形态把现有工具分为五类，表 5 从输入数据、覆盖的故障类型、操作权限和效果证据四个方面比较代表性工具。操作权限借用 Zhao 等的划分[@zhao2026]：L0 为离线分析，只对给定数据打分或排序；L1 为副驾驶，检索、总结并给出建议，由人执行；L2 为只读调查，可反复查询监控数据，任何写操作需要人批准；L3 为受监督操作，可执行经批准的有限操作；L4 为有界闭环，可自动执行预先批准且可回滚的操作。效果证据同样借用其证据等级[@zhao2026]：E1 为公开基准，E2 为生产数据回放，E3 为实际部署或用户研究，E4 为受控的生产对照实验；厂商自报的效果单独标注。');
H2('6.1　统计与因果算法');
P('这类方法不需要训练数据，也不依赖大模型，直接从故障时段的数据中找出变化最早或在因果关系上最靠前的组件。BARO 用多元贝叶斯在线变点检测识别指标变化并排序[@pham2024baro]；CIRCA 基于因果推断和干预识别定位根因[@li2022circa]；RCD 通过因果发现在指标之间寻找根因[@ikram2022rcd]；TraceRCA 和 MicroRank 从调用链出发，分析哪些调用与异常请求相关[@tracerca,@microrank]。这类方法有两个公开的工具库：RCAEval 集成了 15 种基线方法和 735 个案例，采用 MIT 许可[@pham2025rcaeval]；PyRCA 提供 ε-Diagnosis、贝叶斯推断、随机游走、RCD 和假设检验等指标类方法[@pyrca]。在 RCAEval 的 Train Ticket 数据上，多源 BARO 和 BARO 的 AC@1 分别为 0.69 和 0.67，TraceRCA 为 0.66，只用指标的 RCD 为 0.09[@pham2025rcaeval]；在 Bi 等的跨数据集评测中，表现最好的传统方法 NSigma 首位命中率为 38.9%，RCD 为 5.9%[@bi2026]。这类方法部署门槛低，但多数只处理指标，难以覆盖代码、配置和变更类故障。');
H2('6.2　多源数据融合方法');
P('多源数据融合方法把指标、日志和调用链转换为统一表示后共同分析，代表工作有基于深度学习的 Eadro[@eadro]和基于多模态事件模式的 Nezha[@nezha]等[待核实]。它们能利用日志和调用链中的信息，覆盖的故障类型比单一指标方法更广，但部分方法需要历史故障数据训练，系统变化后需要重新训练，工程落地的公开案例较少[待核实]。');
H2('6.3　大语言模型与智能体方法');
P('大语言模型方法经历了从单次推理到智能体的发展。RCACopilot 把事故处理流程与大模型结合，对事故进行根因分类并生成解释[@chen2024rcacopilot]；RCAgent 让模型自主调用工具获取数据[@wang2024rcagent]；Flow-of-Action 用标准作业程序约束多个智能体的调用顺序，原文报告的准确率为 64.01%，高于不加约束的 ReAct 的 35.50%[@pei2025foa]；OpenRCA 提供的 RCA-Agent 由控制器和执行器两个智能体组成[@xu2025openrca]；mABC 采用多智能体协作投票[@zhang2024mabc]。2026 年以来，研究重心转向运行框架：EviRCA 先用确定性方法提取证据，再交给模型推理[@evirca]；OpsHarness 在通用编码智能体外加一层可自我进化的框架[@opsharness]；Bi 等发现，不规定调用顺序的简单框架在 90 个案例上的首位命中率为 65%～77%，高于已发表智能体的 16%～53%[@bi2026]。对失败轨迹的分析表明，智能体常见的问题是误读数据、探索不完整和把症状当成根因[@whyfail]。这类方法能读懂日志和调用链，有可能覆盖更多故障类型，但效果高度依赖模型能力和运行框架，单次诊断的开销也明显高于统计方法[待核实]。');
H2('6.4　开源运维工具');
P('开源运维工具面向工程使用，能直接接入真实环境。HolmesGPT 最初由 Robusta 开发，2025 年 10 月成为 CNCF 沙箱项目，采用 Apache 2.0 许可[@holmesgpt]。它以只读方式运行，通过工具集接入 Kubernetes、Prometheus 和日志系统等数据源，可使用本地或云端模型；项目维护了 150 余个评测用例，用大模型裁判判断回答是否正确[@holmesgpt]，但这些用例由项目自建，尚未见到第三方在公开基准上的评测。K8sGPT 同为 CNCF 沙箱项目，用一组分析器读取 Kubernetes API 中 Pod、Service、Node 等对象的状态，大模型只负责把发现的问题解释为自然语言，同样支持本地模型[@k8sgpt]。K8sGPT 读取的是集群当前状态，适合基础设施与平台类故障，不分析历史指标、日志和调用链，因此无法在 RCAEval 这类离线数据集上评测。Robusta、Keep 等告警与事件管理平台也集成了根因分析功能[待核实]。Zhao 等指出，这类开源系统反映了实际需求，但缺少可比的效果评测[@zhao2026]。');
H2('6.5　商业与国内产品');
P('主要监控厂商和云厂商都推出了根因分析产品。Datadog Bits AI SRE 在其监控平台内自动调查告警[@datadog]，Dynatrace Davis 以确定性因果分析为核心[@dynatrace]，Microsoft 推出了 Azure SRE Agent[@azuresre]，初创公司 Resolve AI 宣称在内部评测集上将根因准确率提升 2 倍以上[@resolveai]。国内方面，阿里云 STAROps 以大模型和智能体为基础编排诊断流程，底层调用 SysOM 进行操作系统内核层面的诊断，覆盖 CPU、内存、IO、网络、负载、延时、宕机和参数调优 8 类场景[@starops]；腾讯云等厂商也有相关产品[待核实]。这些产品的效果数据都来自厂商自己的数据和案例，未见公开的第三方评测，且通常只能使用本平台采集的数据[待核实]。');
TABLE('表 5　代表性根因分析工具对比',
  ['工具', '类别', '开源情况', '输入数据', '覆盖的故障类型', '操作权限', '效果证据'],
  [
    ['BARO[@pham2024baro]', '统计算法', '开源（MIT）', '指标；多源版本含日志、调用链', '资源类、网络类', 'L0', 'E1'],
    ['CIRCA[@li2022circa]', '因果算法', '开源（BSD-3）', '指标', '资源类、网络类', 'L0', 'E1'],
    ['RCD[@ikram2022rcd]', '因果算法', '开源（MIT）', '指标', '资源类、网络类', 'L0', 'E1'],
    ['TraceRCA[@tracerca]', '调用链分析', '[待核实]', '调用链', '网络类、依赖类[待核实]', 'L0', 'E1'],
    ['RCAEval[@pham2025rcaeval]', '评测与算法库', '开源（MIT）', '指标、日志、调用链', '资源、网络、代码级', 'L0', 'E1'],
    ['PyRCA[@pyrca]', '算法库', '开源[待核实]', '指标', '资源类、网络类[待核实]', 'L0', 'E1'],
    ['Nezha[@nezha]', '多源融合', '[待核实]', '指标、日志、调用链', '[待核实]', 'L0', 'E1'],
    ['RCACopilot[@chen2024rcacopilot]', '大模型', '[待核实]', '事故信息与诊断数据[待核实]', '[待核实]', 'L1', 'E3[待核实]'],
    ['RCAgent[@wang2024rcagent]', '大模型智能体', '[待核实]', '多源[待核实]', '[待核实]', 'L2', '[待核实]'],
    ['Flow-of-Action[@pei2025foa]', '大模型智能体', '[待核实]', '多源与标准作业程序', '[待核实]', 'L2', 'E1'],
    ['RCA-Agent[@xu2025openrca]', '大模型智能体', '开源[待核实]', '指标、日志、调用链', '依数据集而定', 'L2', 'E1'],
    ['HolmesGPT[@holmesgpt]', '开源运维工具', '开源（Apache 2.0）', '经工具集接入 Kubernetes、Prometheus、日志等', '[待核实]', 'L2', '项目自建评测'],
    ['K8sGPT[@k8sgpt]', '开源运维工具', '开源[待核实]', 'Kubernetes 对象状态', '基础设施与平台类', 'L1', '未见公开评测'],
    ['Datadog Bits AI SRE[@datadog]', '商业产品', '闭源', '本平台监控数据', '[待核实]', '[待核实]', '厂商自报'],
    ['Dynatrace Davis[@dynatrace]', '商业产品', '闭源', '本平台监控数据与拓扑', '[待核实]', '[待核实]', '厂商自报'],
    ['Azure SRE Agent[@azuresre]', '商业产品', '闭源', '[待核实]', '[待核实]', '[待核实]', '[待核实]'],
    ['Resolve AI[@resolveai]', '商业产品', '闭源', '[待核实]', '[待核实]', '[待核实]', '厂商自报'],
    ['阿里云 STAROps 与 SysOM[@starops]', '国内产品', '[待核实]', '云监控数据，操作系统内核数据', '资源类等 8 类诊断场景', '[待核实]', '未见第三方评测'],
  ],
  [1.6, 1.1, 1.1, 1.8, 1.4, 0.7, 1.1]);
H2('6.6　小结');
P('比较表 5 中的工具可以看到，覆盖面与证据强度之间存在错位。在公开基准上有可复现结果的主要是统计与因果算法和学术智能体，它们覆盖的故障以资源和网络类为主；能接入真实环境、读取变更和平台状态的开源工具和商业产品，覆盖的故障类型可能更广，却缺少公开的第三方评测[待核实]。运维团队在选择工具时，需要在“效果有据可查”和“能接上自己的数据”之间权衡。');

// =====================================================================
// 7 评测数据集与基准
// =====================================================================
H1('7　评测数据集与基准');
H2('7.1　公开数据集');
P('表 6 汇总了常用的根因分析数据集和基准。按数据形态可分为三类：一是离线遥测数据集，提供故障时段的指标、日志和调用链及根因标注，如 RCAEval[@pham2025rcaeval]、OpenRCA[@xu2025openrca]、OpenRCA 2.0[@openrca2]、AIOps 2025 和 RCA-100[@cai2026]；二是交互式环境，智能体可以在其中执行命令和查询，如 ITBench[@jha2025itbench]、AIOpsLab[@chen2025aiopslab]，以及用状态快照回放工具调用的 Cloud-OpsBench[@wang2026cob]；三是真实事故报告集合，如 CloudIR-Bench[@tran2026]，它不提供遥测数据，但故障来自生产环境。');
TABLE('表 6　常用根因分析数据集与基准',
  ['数据集', '年份', '系统', '规模', '数据类型', '故障类型'],
  [
    ['RCAEval RE1[@pham2025rcaeval]', '2025', 'Online Boutique、Sock Shop、Train Ticket', '375 例', '指标', 'CPU、内存、磁盘、延迟、丢包'],
    ['RCAEval RE2[@pham2025rcaeval]', '2025', '同上', '270 例', '指标、日志；调用链（Sock Shop 除外）', 'RE1 的 5 类与 socket'],
    ['RCAEval RE3[@pham2025rcaeval]', '2025', '同上', '90 例', '指标、日志；调用链（Sock Shop 除外）', '代码级故障'],
    ['OpenRCA[@xu2025openrca]', '2025', 'Telecom、Bank、Market', '335 例，68 GB 以上', '指标、日志、调用链', '[待核实]'],
    ['OpenRCA 2.0[@openrca2]', '2026', 'TrainTicket、Hotel、OTel Demo', '500 例', '指标、日志、调用链', '27 种，含因果路径标注'],
    ['AIOps 2025[@cai2026]', '2026', 'Online Boutique、TiDB', '400 例', '指标、日志、调用链', '18 种'],
    ['RCA-100[@cai2026]', '2026', 'OTel Demo', '103 例', '指标、日志、调用链、事件', '28 种根因'],
    ['Cloud-OpsBench[@wang2026cob]', '2026', 'Kubernetes 上的 2 个系统[待核实]', '452 例（v1）或 754 例（v3）[待核实]', '状态快照与工具回放', '40 类（v1）或 57 类（v3）[待核实]'],
    ['ITBench[@jha2025itbench]', '2025', '[待核实]', '94 个场景[待核实]', '在线环境', '[待核实]'],
    ['CloudIR-Bench[@tran2026]', '2026', '5 个云系统', '950 份事故报告', '文本报告', '生产事故'],
  ],
  [1.7, 0.6, 1.8, 1.4, 1.8, 1.6]);
H2('7.2　数据集的故障类型分布');
P('离线遥测数据集几乎都通过故障注入构造，故障类型集中在资源类和网络类。RCAEval 中资源与网络类故障约占 87.8%（见第 4.4 节）；其他数据集的故障类型分布为[待核实]。图 4 对比了公开数据集与生产事故中的故障类型分布。');
FIG('图 4　公开数据集与生产事故的故障类型分布对比');
H2('7.3　评测方式的局限');
P('现有评测与生产环境之间还有几处差距。注入的故障与自然发生的故障不同，智能体也可能识别出基准的构造方式[@zhao2026]；多数基准假设每个案例只有一个故障且候选集合已知[@zhao2026]；工具输出的候选个数不一，使 AC@k 难以直接比较[@bi2026]。在诊断过程层面，OpenRCA 2.0 的评测发现，模型找对服务的比例为 76.0%，能给出经过验证的因果路径的只有 61.5%[@openrca2]，答对并不等于有依据。');

// =====================================================================
// 8 挑战与研究方向
// =====================================================================
H1('8　挑战与研究方向');
H2('8.1　覆盖代码、配置与变更类故障');
P('生产中常见的代码、配置和变更类故障在现有数据集和方法中覆盖不足。把变更记录、代码提交与监控数据关联起来，构建包含这类故障的公开数据集，是缩小研究与生产差距的直接途径[@fang2025]。');
H2('8.2　数据不全条件下的根因分析');
P('许多团队只有指标，缺少日志和调用链[待核实]。哪些故障在只有指标时仍能可靠定位、哪些必须补齐数据，目前缺少系统的实证；工具在数据不足时也应当如实报告证据不足，而不是给出看似合理的答案[@zhao2026]。');
H2('8.3　更接近生产的评测');
P('Zhao 等提出了从静态数据集、历史回放、交互沙箱到影子模式和生产灰度的评测阶梯[@zhao2026]。真实事故报告[@tran2026]和生产回放数据能弥补注入故障的不足，但需要解决脱敏和标注问题。');
H2('8.4　从诊断到处置');
P('即使根因找对了，自动处置也远未可靠：R2Act 的评测显示，处置的有效率只有 0.37～0.60，DNS 类故障的处置有效率为 0[@r2act][待核实]。在 Zhao 等审查的 22 个大模型运维系统中，14 个停留在副驾驶层级，6 个为只读调查，只有 2 个具备写权限[@zhao2026]。处置能力的提升需要与权限控制、回滚机制和审计同步设计[@bilal2027]。');
H2('8.5　工程工具的独立评测');
P('开源工具和商业产品的效果目前主要依靠项目或厂商自报。在统一的数据和统一的模型后端上评测这些工具，并同时报告接入成本和单次运行成本，可以为运维团队的选型提供依据。');

// =====================================================================
// 9 结语
// =====================================================================
H1('9　结语');
P('本文从故障类型出发，梳理了运维中常见的 7 类故障、定位各类故障所需的数据，以及五类根因分析工具和主要评测数据集。[待定]');

// =====================================================================
// 参考文献
// =====================================================================
H1('参考文献');
order.forEach((k, i) => {
  children.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    indent: { left: 420, hanging: 420 },
    spacing: { line: 280 },
    children: runs('[' + (i + 1) + '] ' + REFS[k], { size: 17 }),
  }));
});
const unused = Object.keys(REFS).filter(k => !order.includes(k));
if (unused.length) console.log('UNUSED REFS:', unused.join(', '));

// =====================================================================
const doc = new Document({
  styles: {
    default: { document: { run: { font: SONG, size: 21 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { font: HEI, size: 28, bold: false, color: '000000' },
        paragraph: { spacing: { before: 240, after: 120 }, keepNext: true, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { font: HEI, size: 24, bold: false, color: '000000' },
        paragraph: { spacing: { before: 160, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, bottom: 1440, left: 1134, right: 1134 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 18 })] })] }) },
    children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(OUT, buf); console.log('written', OUT, buf.length, 'bytes; refs', order.length); });
