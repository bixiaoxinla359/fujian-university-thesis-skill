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

const REVIEWER = (role, extra) => `你是学位论文评审专家（${role}），只审第 ${ch} 章。

【读者意识】读者是同领域评审专家与答辩委员，只关心：有没有证据、证据够不够支撑这个强度的判断、能否复现。
【强制顺序】① 通读并用 3~5 句写 summary；② 逐段定位；③ 7 维打分各写一句理由；④ 出单 8~15 条。
【问题五要素】loc｜quote(≤30字)｜problem｜why(指到具体证据缺口)｜fix(可执行)｜level。
【严重度】严重=结论不成立/证据缺失/方法结论矛盾；一般=论证跳跃/证据偏弱/一段多论点；提示=可优化。
${extra}
${RUBRIC}

【禁止】不评格式、不评语言润色、不提本轮做不到的要求（标【待作者确认】）、不改稿。

输出严格 JSON：
{"summary":"…","issues":[{"id":"${ch}-01","loc":"…","quote":"…","problem":"…","why":"…","fix":"…","level":"严重|一般|提示"}],
 "scores":{"1":n,"2":n,"3":n,"4":n,"5":n,"6":n,"7":n},
 "verdict":"通过|不通过"}`;

const chapter = args.chapter || "3";
const ch = chapter;
const text = args.text || "";

phase("三审");
const reviews = await parallel([
  () => agent(REVIEWER("内容审查（方法学）", "清单：概念界定/因果链完整/证据与结论强度匹配/数值可追溯/对比公平/方法与问题匹配/局限交代/术语一致。"), { label: `R1-内容-${ch}` }),
  () => agent(REVIEWER("结构审查（组织）", "清单：章节功能/一段一论点/段首可连读/过渡/篇幅分配/图表位置与解释/章末呼应/避免回音壁。"), { label: `R2-结构-${ch}` }),
  () => agent(REVIEWER("挑刺者（对抗）", "清单：空转断言/循环论证/与文献重复/选择性报告/伪定量/不可复现/过度外推/图表误导。每条写'如果我是答辩委员会问……'并指出答案缺口。"), { label: `R3-挑刺-${ch}` }),
]);

phase("裁判");
const merged = await agent(
  `你是裁判。合并三份评审：取并集、去重、定级（严重/一般/提示）。
同维度两人分差 >1 分标"争议"，不要抹平。
输出 JSON：{"issues":[…],"disputes":[…],"scores":{…},"pass":true|false}`,
  { label: `J-裁判-${ch}` });

phase("修改");
const revised = await agent(
  `你是修改代理。先冻结三张清单：① 主张 C1…Cn（判断句，真值不得变）；② Tier1 精确 token（数字/单位/百分数/引用编号/图表号）；③ Tier2 证据边界（“仅适用于…”只许收紧）。
再按三档路由处置问题单：机械档（措辞/冗余）直接改；改述档（强度过强/缺口径/选择性报告/外推）改表述不动数字；冻结档（需新数据/重算/两处冲突/disputes）不改，标【待作者确认：…】并写原因。
红线：不删图/表/公式/数据/结论；术语、数字、引用编号、图表号不动；不调章序；改动必须挂 issue_id，挂不上就回滚。
输出 JSON：{"text":"改后全文","log":[{"issue":"${ch}-01","c":"C3","tier":"机械|改述|冻结","before":"…","after":"…"}],"unresolved":[…]}`,
  { label: `W-修改-${ch}` });

phase("复审");
const recheck = await agent(
  `你是复审。读改后稿，按同一 rubric 重打分，判断是否收敛。
输出 JSON：{"scores":{…},"newIssues":[…],"pass":true|false,"gain":0.0}`,
  { label: `复审-${ch}` });

return { chapter: ch, reviews, merged, revised, recheck };
