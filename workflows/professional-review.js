// 专业审查（第 ⑤ 步）：按章跑「三审 → 裁判 → 修改 → 复审」
// 用法：workflow 工具调用本脚本，args = { chapters: [{no:"3", text:"…"}, …], rubric: "…" }
// 说明：每章一次 pipeline；三审并行且互不可见；裁判只做并集与分级；修改不得删内容。

export const meta = {
  name: "thesis-professional-review",
  description: "学位论文专业审查：三审并行、裁判并集、修改、复审，按章收敛",
  phases: [
    { title: "三审", detail: "R1 内容 / R2 结构 / R3 挑刺，独立出单并打分" },
    { title: "裁判", detail: "并集去重、定级、标争议" },
    { title: "修改", detail: "按问题单改，不删内容，改动挂问题号" },
    { title: "复审", detail: "重读改后稿，重打分，判收敛" },
  ],
};

const RUBRIC = args.rubric || `评分维度（每项 0~5）：
1 论证链完整（每个结论可回溯到试验/计算/文献）
2 证据充分（数据、对比、误差或统计口径）
3 机制深度（讲清"为什么"）
4 结论-证据一致（强度匹配，无过度外推）
5 段落组织（一段一论点，首句可独立成立）
6 篇幅匹配（方法≥40%，结果不喧宾夺主）
7 学术表述（无元话语、术语稳定）`;

const REVIEWER = (role, extra) => `你是学位论文评审专家，角色：${role}。
只审本章（第 ${ch} 章），不越界评论其他章。${extra}

${RUBRIC}

输出严格 JSON：
{"issues":[{"id":"${ch}-01","loc":"3.2 第3段","level":"严重|一般|提示","problem":"…","why":"…","fix":"…"}],
 "scores":{"1":n,...},
 "verdict":"通过|不通过"}
要求：8~15 条；严重项必须给出"为什么站不住"；不评价格式（那是合规审查的事）。`;

const chapter = args.chapter || "3";
const ch = chapter;
const text = args.text || "";

phase("三审");
const reviews = await parallel([
  () => agent(REVIEWER("内容审查", "只管：机制解释是否到位、结论是否有证据、方法能否复现。"), { label: `R1-内容-${ch}` }),
  () => agent(REVIEWER("结构审查", "只管：章节逻辑、段落切分、过渡、篇幅分配、图表与正文配合。"), { label: `R2-结构-${ch}` }),
  () => agent(REVIEWER("挑刺者", "专找'看起来完整、实则空转'：无证据断言、循环论证、与文献重复。每条须说明为什么站不住。"), { label: `R3-挑刺-${ch}` }),
]);

phase("裁判");
const merged = await agent(
  `你是裁判。合并三份评审：取并集、去重、定级（严重/一般/提示）。
同维度两人分差 >1 分标"争议"，不要抹平。
输出 JSON：{"issues":[…],"disputes":[…],"scores":{…},"pass":true|false}`,
  { label: `J-裁判-${ch}` });

phase("修改");
const revised = await agent(
  `你是修改代理。按问题单逐条改第 ${ch} 章，每处改动挂问题号。
红线：不删图/表/公式/数据/结论；术语、数字、引用编号、图表号一律不动；不调章序。
输出 JSON：{"text":"改后全文","log":[{"issue":"${ch}-01","before":"…","after":"…"}]}`,
  { label: `W-修改-${ch}` });

phase("复审");
const recheck = await agent(
  `你是复审。读改后稿，按同一 rubric 重打分，判断是否收敛。
输出 JSON：{"scores":{…},"newIssues":[…],"pass":true|false,"gain":0.0}`,
  { label: `复审-${ch}` });

return { chapter: ch, reviews, merged, revised, recheck };
