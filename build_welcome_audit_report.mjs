import fs from "node:fs/promises";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const OUTPUT_DIR = "outputs/welcome-audit-20260508";
const OUTPUT_FILE = `${OUTPUT_DIR}/welcome_to_my_life_audit_report.xlsx`;

const proposalName = "《欢迎来到我的人生》节目方案0122";
const proposalOwner = "野猴子文化工作室";
const exclusionList = [
  "欢迎来到我的人生",
  "野猴子文化工作室",
  "Rebecca Yang",
  "杨媛草",
  "《奇妙的蛋生》",
];

const dimensionScores = [
  {
    dimension: "节目概念",
    finding: "“宝宝诞生也是妈妈诞生”具有人文温度，但“妈妈成长指南 + 女性精神启明 + 真实妈妈群像”已是公开市场常见母职叙事。",
    score: 56,
    tag: "需优化",
    priority: "中",
    next: "把命题从泛母职成长改成可被品牌或平台独占的具体观察框架。",
  },
  {
    dimension: "节目机制",
    finding: "“双样本纪实 + 明星妈妈观察员 + 专家建议收尾”的结构与多起品牌微综艺、观察综艺的成熟公式高度接近。",
    score: 68,
    tag: "高相似风险",
    priority: "高",
    next: "重构观察机制，加入可执行的任务、干预或数据化追踪，而不是只做点评式观察。",
  },
  {
    dimension: "创意内容",
    finding: "身份接纳、家庭关系、完美妈妈陷阱、父职缺位、产后代价、自我实现等议题真实有效，但题库本身并不新。",
    score: 61,
    tag: "高相似风险",
    priority: "高",
    next: "缩窄到一个更锐利的主题轴，避免“母职议题大全”式平铺。",
  },
  {
    dimension: "品牌合作",
    finding: "提案暂未给出明确品牌合作机制，因此暂无同构风险，但也缺少可销售的品牌嵌入抓手。",
    score: 45,
    tag: "需优化",
    priority: "中",
    next: "让品牌产品或服务成为角色解决问题的方法，而不是后置赞助位。",
  },
  {
    dimension: "媒介与预算",
    finding: "媒介排期、预算结构、KPI闭环未清楚提供，现阶段难判断执行上的独特性。",
    score: 24,
    tag: "较新颖/待补充",
    priority: "低",
    next: "补足分阶段传播、转化路径和预算分配，形成完整商业闭环。",
  },
  {
    dimension: "执行结构",
    finding: "6集45分钟纪实观察、明星达人陪看、专家支撑与章节化议题推进，整体结构成熟但市场同源感较强。",
    score: 66,
    tag: "高相似风险",
    priority: "高",
    next: "优先改结构，不要只改文案和视觉。",
  },
];

const weightedAverage = (
  dimensionScores[0].score * 0.25 +
  dimensionScores[1].score * 0.25 +
  dimensionScores[2].score * 0.2 +
  dimensionScores[3].score * 0.1 +
  dimensionScores[4].score * 0.1 +
  dimensionScores[5].score * 0.1
).toFixed(1);

const extractionRows = [
  [
    "核心主题",
    "以“宝宝的诞生，也是妈妈的诞生”为情感锚点，聚焦当代妈妈在母职中的身份重塑与新生。",
    "让妈妈而非宝宝成为叙事主体，方向正确。",
    "有情绪穿透力，是当前提案最值得保留的起点。",
    "见第6页。",
    "保留",
  ],
  [
    "节目主旨",
    "“给所有母亲的成长指南，给每位女性的精神启明”。",
    "把节目从育儿内容拔高到女性成长内容。",
    "价值观清晰，但口径偏大、偏泛。",
    "见第7页；需收窄为单一可传播主张。",
    "需收窄",
  ],
  [
    "目标人群",
    "正在经历或准备突破母职迷茫期的新手妈妈，聚焦城市中产，也辐射县城新青年；兼顾泛女性与精致妈妈观看兴趣。",
    "受众面足够大，具备平台内容潜力。",
    "覆盖面广，但人群画像仍偏媒体化表述。",
    "见第8-10页。",
    "清晰",
  ],
  [
    "核心洞察",
    "社会长期只关注新生儿，却忽视妈妈也在经历一次巨大的心理、生理和社会身份变化。",
    "符合当代女性内容趋势，也能引发共鸣。",
    "洞察真实，但公开市场已有较多类似表达。",
    "见第6页。",
    "中度同源",
  ],
  [
    "节目形式/机制",
    "正片45分钟×6集；素人妈妈纪实 + 明星/达人观察；每集选择2位差异鲜明、处于相同生育阶段的妈妈作为对照组。",
    "纪实+观察兼顾可看性与话题性。",
    "“双样本对照”是本提案少数可继续放大的结构差异点。",
    "见第10、12页。",
    "可强化",
  ],
  [
    "观察室设计",
    "每集加入明星妈妈作为“精致妈妈观察员”，趣味点评样本故事并分享自身经验。",
    "增强综艺感与陪看感。",
    "这是最容易与市面母婴观察综艺撞型的部分。",
    "见第11-12页。",
    "高相似",
  ],
  [
    "专家支撑",
    "片尾由权威心理专家和社会学家为妈妈困境提出建议与疏导，并与观察员互动。",
    "让节目更具“解决问题”属性。",
    "专家收尾是成熟结构，但缺少独特方法论。",
    "见第12页。",
    "高相似",
  ],
  [
    "KOL/榜样团",
    "拟邀抖音博主与KOL参与拍摄，包括二胎妈妈、职场妈妈、高龄初孕妈妈等样本。",
    "扩大圈层外传播并增强真实案例密度。",
    "人物矩阵丰富，但与常见内容营销阵容接近。",
    "见第13页。",
    "成熟打法",
  ],
  [
    "内容章节结构",
    "6个章节覆盖：接纳新身份、处理家庭关系、走出完美妈妈陷阱、父职协作、面对身体/职业代价、母亲身份与自我实现。",
    "章节完整，便于招商和传播拆条。",
    "议题库全面，但容易显得“每个热点都想讲”。",
    "见第14-19页。",
    "需聚焦",
  ],
  [
    "品牌合作",
    "未明确提供具体品牌共创机制、产品角色、权益设计或转化链路。",
    "说明当前更像内容策划初稿而非整合营销成案。",
    "这反而给后续差异化改造留出空间。",
    "商业化缺口明显。",
    "缺失",
  ],
  [
    "视觉/表达风格",
    "轻松、治愈、观察、纪实；借年轻人喜欢的视听语言讲母职议题。",
    "降低女性议题的观看门槛。",
    "风格方向正确，但缺乏独有视觉资产。",
    "见第10页。",
    "待定义",
  ],
  [
    "媒介排期 / 预算结构 / KPI",
    "未清楚提供。",
    "商业可执行性仍待补充。",
    "暂不构成查重高风险，但会影响销售说服力。",
    "需后补。",
    "未明确提供",
  ],
];

const similarCases = [
  [
    "《了不起的妈妈》",
    "Tencent 腾讯",
    "2022-04",
    "https://www.digitaling.com/projects/245930.html",
    "跟踪12位母亲，从育儿视角观察当下中国女性，强调妈妈主体性，并以分集议题化海报呈现不同困境与成长。",
    "议题命题 / 妈妈群像 / 纪录片表达",
    "公开项目页",
    65,
    "证明“从孩子视角看妈妈成长”并非新命题，且“多议题分集”结构已公开存在。",
  ],
  [
    "袋鼠妈妈真实叙事纪录内容",
    "Kangaroo Mommy 袋鼠妈妈",
    "2025-05",
    "https://www.digitaling.com/projects/351980.html",
    "以12位新手妈妈真实故事切入，聚焦产后身材焦虑、职育平衡、育儿观冲突，并叠加明星与育儿专家解读。",
    "样本结构 / 新手妈妈议题 / 明星专家矩阵",
    "公开项目页",
    78,
    "这是当前最接近提案“新手妈妈 + 真实纪录 + 明星/专家”的公开品牌案例。",
  ],
  [
    "《奇葩自护说》及观察式直播综艺",
    "Aptamil 爱他美",
    "2020-08",
    "https://www.digitaling.com/projects/139601.html",
    "先做品牌专属微综艺，再发酵成真人观察式直播综艺，邀请明星、专家团、妈妈团围绕育儿问题辩论和解惑。",
    "节目结构 / 观察室 / 专家解惑",
    "公开项目页",
    74,
    "与提案的“观察员 + 专家 + 妈妈议题讨论”组合接近度很高。",
  ],
  [
    "《上班啦！妈妈》",
    "爱奇艺 / 沐光时代（品牌化合作节目）",
    "2021-04",
    "https://www.digitaling.com/projects/182615.html",
    "国内首档职场妈妈成长观察类真人秀，采用“真人秀纪录 + 观察室棚拍”的形式，围绕真实妈妈困境寻找解决方案。",
    "真人纪实 / 观察室 / 社会议题",
    "公开项目页",
    69,
    "说明“真实样本 + 观察室 + 女性困境解决”已是成熟节目表达。",
  ],
  [
    "《今天别叫我妈妈》",
    "Babycare",
    "2024-05-11",
    "https://socialbeta.com/campaign/20916",
    "提出“没有妈感也是好妈妈”，强调看见女性在成为母亲之前的每一个身份，反对“妈妈应该有的样子”。",
    "母职解绑 / 女性主体表达",
    "行业案例报道",
    71,
    "与提案“欢迎来到‘我’的人生”“妈妈也是自己”的价值表达高度同向。",
  ],
  [
    "“爸爸带娃 妈妈快乐”",
    "Babycare",
    "2022-05-09",
    "https://socialbeta.com/campaign/11331",
    "以“爸爸带娃 妈妈快乐”为口号，推动爸爸进入育儿场景，减轻妈妈负担。",
    "父职分担 / 家庭协作议题",
    "行业案例报道",
    68,
    "与提案第4章“把猪队友变成合伙人”议题高度相邻。",
  ],
  [
    "《成为「一个」母亲》",
    "HBN",
    "2024-05-09",
    "https://socialbeta.com/campaign/20887",
    "通过纪录片记录独抚妈妈的真实生活，呈现误解、偏见与自我发光的过程。",
    "真实纪录 / 社会议题 / 母亲身份",
    "行业案例报道",
    62,
    "在“看见被忽视的妈妈群体”这一角度上与提案存在表达共振。",
  ],
  [
    "《重返职场的妈妈，她们真的很辛苦！》",
    "Zespri 佳沛",
    "2017-08",
    "https://www.digitaling.com/projects/24132.html",
    "中国第一条品牌化社会话题纪录片，围绕多角色女性与重返职场妈妈展开，先用调查与纪录内容引发公共讨论，再延展互动和转化。",
    "女性成长 / 职场妈妈 / 纪录片",
    "公开项目页",
    58,
    "与提案第5-6章的“职业代价”“我仍是我”章节存在明显主题同源。",
  ],
];

const similarityRows = [
  [
    "“宝宝的诞生，也是妈妈的诞生”总体命题",
    "Babycare《今天别叫我妈妈》 / HBN《成为「一个」母亲》 / Zespri职场妈妈纪录片",
    "都在强调“妈妈之前先是女性/个体”，反对单一母职标签，鼓励重新看见女性主体。",
    70,
    "高相似风险",
    "价值观方向先进，但市场中已有大量“妈妈也是自己”的表达，若不落到独特机制，很容易被归入同类内容。",
    "把价值观变成独有方法论，例如“母职决策实验”“家庭协作恢复计划”，而不是继续停留在宣言层。",
    "https://socialbeta.com/campaign/20916 ; https://socialbeta.com/campaign/20887 ; https://www.digitaling.com/projects/24132.html",
  ],
  [
    "六章节议题库",
    "《了不起的妈妈》 / 袋鼠妈妈真实叙事内容 / 《上班啦！妈妈》",
    "身份焦虑、家庭关系、完美妈妈压力、父职分工、职业影响、自我实现，均在公开案例中反复出现。",
    63,
    "高相似风险",
    "议题是真问题，但组合方式更像“母职热门话题清单”。",
    "缩减到2-3个更锋利的主轴，把其余内容变成支线，而不是平行铺陈。",
    "https://www.digitaling.com/projects/245930.html ; https://www.digitaling.com/projects/351980.html ; https://www.digitaling.com/projects/182615.html",
  ],
  [
    "双样本对照式真人纪实",
    "《了不起的妈妈》 / 袋鼠妈妈真实叙事内容",
    "公开案例也都使用多位妈妈样本来呈现不同处境与育儿观，但很少强调“同阶段人格对照”。",
    55,
    "需优化",
    "这是提案相对有潜力的差异点，但还没有被方法化放大。",
    "把“对照”升级成可重复的比较模型，例如同阶段、同任务、同冲突、同干预后的变化追踪。",
    "https://www.digitaling.com/projects/245930.html ; https://www.digitaling.com/projects/351980.html",
  ],
  [
    "明星妈妈观察员 + 专家收尾",
    "爱他美《奇葩自护说》 / 《上班啦！妈妈》 / 袋鼠妈妈真实叙事内容",
    "都采用明星/嘉宾输出观点，再叠加专家解读，为妈妈议题提供情绪共鸣与知识背书。",
    79,
    "高相似风险",
    "这是最成熟、也最容易被识别为“已有模板”的节目层结构。",
    "把观察员改为“干预角色”或“任务参与者”，让专家提前介入，而不是片尾总结。",
    "https://www.digitaling.com/projects/139601.html ; https://www.digitaling.com/projects/182615.html ; https://www.digitaling.com/projects/351980.html",
  ],
  [
    "KOL妈妈榜样团",
    "袋鼠妈妈真实叙事内容 / 爱他美观察综艺",
    "都通过明星、达人、妈妈团来放大真实样本故事，兼顾传播与背书。",
    72,
    "高相似风险",
    "人物矩阵虽然有效，但当前配置仍是行业成熟拼法。",
    "减少“标准达人名单”，增加真正能制造观点冲突或解决问题的特殊角色，如伴侣、婆婆、雇主、助产士。",
    "https://www.digitaling.com/projects/351980.html ; https://www.digitaling.com/projects/139601.html",
  ],
  [
    "父职议题“把猪队友变成合伙人”",
    "Babycare“爸爸带娃 妈妈快乐”",
    "都直接把家庭育儿责任分配、爸爸参与不足当作传播核心。",
    68,
    "高相似风险",
    "议题热度很高，但只要停留在口号和立场，就很容易同质化。",
    "把父职议题改成可执行任务，例如48小时家务分工实验、伴侣协作评分、照护角色交换。",
    "https://socialbeta.com/campaign/11331",
  ],
  [
    "“我仍是我”与女性自我实现章节",
    "Babycare《今天别叫我妈妈》 / Zespri职场妈妈纪录片 / HBN《成为「一个」母亲》",
    "都强调母亲身份之外的个体价值、职业与自我恢复。",
    66,
    "需优化",
    "表达同向但不意味着不能做，关键在于如何给出新观察角度。",
    "建议从“我仍是我”改为更具体的“我怎样把自己找回来”，用任务与时间线增强独特性。",
    "https://socialbeta.com/campaign/20916 ; https://www.digitaling.com/projects/24132.html ; https://socialbeta.com/campaign/20887",
  ],
  [
    "制作团队具备同议题纪录片经验",
    "同团队既往作品《奇妙的蛋生》",
    "同团队在生育议题上已有公开作品积累。",
    0,
    "不纳入评分",
    "这是同团队背景，不应作为查重证据使用。",
    "仅在URL汇总中记录并排除。",
    "https://news.cyol.com/gb/articles/2021-05/19/content_9oj4pTaGq.html",
  ],
  [
    "品牌合作与商业化设计",
    "无强公开对应案例",
    "提案当前没有清楚给出品牌嵌入、媒介转化和预算机制。",
    22,
    "较新颖/待补充",
    "由于缺少信息，暂未形成可比高风险，但商业可售性不足。",
    "把品牌角色前置进节目机制，而不是后置招商页。",
    "无",
  ],
];

const innovationRows = [
  [
    "“宝宝的诞生，也是妈妈的诞生”",
    "中高原创性",
    "这句话兼顾情感力度与母职主体性，能把妈妈从“配角”位置拉回中心。",
    "公开案例常讲“妈妈也是自己”，但很少把“妈妈的诞生”作为第一句锚点。",
    "高",
    "高保留",
  ],
  [
    "同生育阶段的双妈妈对照",
    "中原创性",
    "相比单人肖像纪录片，它更适合展示选择差异、价值观冲突和成长路径。",
    "现有公开案例多为多人物并列，较少做到“同阶段对照”。",
    "高",
    "高保留",
  ],
  [
    "明星妈妈观察员",
    "低原创性",
    "观察室与陪看结构已高度成熟，观众很容易联想到现有她综艺与品牌观察综艺。",
    "爱他美、《上班啦！妈妈》、袋鼠妈妈案例都已验证过这一路数。",
    "低",
    "低保留",
  ],
  [
    "片尾专家统一收束",
    "低原创性",
    "更像知识型内容的标准收口动作，而非差异化创意装置。",
    "品牌育儿内容中常见。",
    "中",
    "可改造",
  ],
  [
    "6大母职议题全覆盖",
    "中低原创性",
    "真实但易散，像议题罗列而非独特创作框架。",
    "腾讯、袋鼠妈妈、Babycare、Zespri等都覆盖了其中大部分议题。",
    "中",
    "需重组",
  ],
  [
    "女性纪录视角与团队能力",
    "执行优势",
    "团队在女性议题、纪录片与商业纪录内容上有持续积累，利于做出真实质感。",
    "这是制作竞争力，不是创意独特性本身。",
    "高",
    "保留为能力背书",
  ],
  [
    "品牌化方法论缺口",
    "创新缺口",
    "当前缺的不是“议题”，而是一个品牌可独占、可量化、可传播的节目装置。",
    "公开案例已经把“情绪共鸣 + 妈妈故事”做得很多。",
    "极高",
    "优先补齐",
  ],
];

const optimizationRows = [
  [
    "核心概念优化",
    "主张过大、同类表达较多。",
    "把“欢迎来到我的人生”落到一个独特框架，例如“母职决策实验”“妈妈重返自我计划”或“家庭协作恢复指南”。",
    "先定义节目唯一方法论，再反推每一集议题。",
    "降低概念撞型，提升提案可记忆性。",
    "高",
  ],
  [
    "活动机制优化",
    "当前更像被观察，而不是被推动发生变化。",
    "在节目中加入任务、实验、干预、复盘、前后对照，而不是单纯记录和点评。",
    "为每一集设计一个必须完成的真实挑战。",
    "形成区别于现有观察综艺的结构资产。",
    "高",
  ],
  [
    "品牌合作优化",
    "暂无品牌角色与转化链路。",
    "让品牌成为“帮助妈妈解决问题”的工具或服务，而不是棚内口播或片尾露出。",
    "把产品/服务嵌进任务、陪伴、修复、协作四个环节。",
    "增强招商说服力，也减少泛议题空转。",
    "高",
  ],
  [
    "视觉/IP优化",
    "只有温暖纪实气质，缺少专有识别物。",
    "建立节目自己的视觉方法，如“母职雷达图”“协作得分板”“重返自我时间线”。",
    "让每集都沉淀可截图、可传播、可延展的视觉资产。",
    "提升品牌化与二次传播效率。",
    "中",
  ],
  [
    "短视频脚本优化",
    "目前更像长节目提案，缺少切条爆点设计。",
    "预先为短视频设计“真心话告白”“家庭协作实验”“反差对照”“第一次做回自己”等脚本模板。",
    "先写拆条逻辑，再回推正片结构。",
    "提升社媒传播可执行性。",
    "中",
  ],
  [
    "周边产品优化",
    "未明确提供周边或互动载体。",
    "不要做普通周边，改做情绪/决策工具，例如母职沟通卡、家庭协作表、自我恢复打卡册。",
    "让节目衍生物成为参与工具而非纪念品。",
    "有助于品牌长期资产沉淀。",
    "中",
  ],
  [
    "终端店面优化",
    "暂无线下承接场景。",
    "如需线下化，应设计为“妈妈支持站”“伴侣协作工作坊”或沉浸式复盘展，而不是普通打卡展。",
    "线下环节必须继续推动故事，而不是只做陈列。",
    "提升整合营销完整度。",
    "中",
  ],
  [
    "媒介与预算优化",
    "缺少传播节奏与预算依据。",
    "按“预热共鸣—正片发酵—议题互动—服务转化”拆阶段，并匹配不同平台任务。",
    "补齐KPI、预算占比和每阶段素材责任表。",
    "从内容提案升级成可卖方案。",
    "中",
  ],
];

const revisedDirectionRows = [
  [
    "修订核心主张",
    "给所有母亲的成长指南",
    "改为“看见妈妈如何把自己找回来”的行动型主张",
    "示例：欢迎来到我重返自己的第一年",
    "能把泛口号改成更独特的观察框架",
  ],
  [
    "修订人群策略",
    "新手妈妈泛女性群像",
    "按“刚生完 / 准备复工 / 协作失衡 / 自我恢复中”做更具体分层",
    "每一层对应不同任务与品牌解决方案",
    "减少泛人群表达造成的普通感",
  ],
  [
    "修订节目结构",
    "纪实 + 观察 + 专家建议",
    "纪实 + 干预 + 复盘 + 阶段性成果",
    "让人物不是被讲述，而是在镜头里发生变化",
    "显著拉开与常规观察综艺的距离",
  ],
  [
    "修订观察机制",
    "明星妈妈棚内陪看",
    "让观察角色变成任务发起人、陪练者或见证人",
    "例如伴侣协作挑战、雇主沟通挑战、身体恢复挑战",
    "把评论式结构改成事件式结构",
  ],
  [
    "修订KOL策略",
    "妈妈达人榜样团",
    "减少标准达人站台，增加能制造冲突或解法的关键关系人",
    "例如丈夫、婆婆、月嫂、心理咨询师、用工方",
    "提升内容独特性与讨论深度",
  ],
  [
    "修订品牌嵌入方式",
    "未明确",
    "品牌必须进入“问题解决”环节",
    "例如品牌支持妈妈恢复、协作、休息、沟通、记录、服务连接",
    "避免节目与品牌两张皮",
  ],
  [
    "修订短视频传播",
    "依赖节目自然切条",
    "先定义强传播母题，再生成短视频模板",
    "如“妈妈最不想听到的一句话”“伴侣第一次独立带娃48小时”",
    "让传播内容不只是节目摘要",
  ],
  [
    "修订线下承接",
    "未明确",
    "线下如果存在，应与节目任务同构",
    "如协作实验营、妈妈恢复站、情绪支持空间",
    "提升整合营销闭环能力",
  ],
];

const riskRows = [
  [
    "节目概念",
    "中相似风险",
    56,
    "概念方向真实有效，但“妈妈也是自己”的表达已广泛被品牌使用。",
    "用更具体的结构装置替换大口号。",
    "策略团队优先重写核心主张。",
  ],
  [
    "节目机制",
    "中高相似风险",
    68,
    "双样本纪实虽然有可取处，但观察员与专家结构明显接近既有品牌综艺公式。",
    "重构成任务/干预型机制。",
    "内容团队与总导演共同改结构。",
  ],
  [
    "创意内容",
    "中高相似风险",
    61,
    "议题覆盖面大，但与公开母婴/女性内容议题重叠显著。",
    "聚焦少数高辨识度主轴。",
    "策划团队重做选题树。",
  ],
  [
    "品牌合作",
    "中风险",
    45,
    "暂无同构证据，但也暂无品牌差异化抓手。",
    "设计品牌参与问题解决的路径。",
    "商务与策略联合补方案。",
  ],
  [
    "媒介与预算",
    "低风险 / 高不确定性",
    24,
    "因信息缺失无法形成高风险判断。",
    "补齐排期、预算与KPI。",
    "媒介与商务补全。",
  ],
  [
    "执行结构",
    "中高相似风险",
    66,
    "节目体裁、章节推进和观察室配置均偏成熟模板。",
    "优先改结构，再谈视觉。",
    "项目负责人统筹重构。",
  ],
];

const urlLogRows = [
  [
    "Batch 1",
    "\"欢迎来到我的人生\" 节目方案 野猴子文化",
    "https://www.fxbaogao.com/detail/5289895",
    "《欢迎来到我的人生》节目方案0122 - 发现报告",
    "fxbaogao.com",
    "野猴子文化工作室",
    "Excluded - same company",
    "同项目公开转载/同主体内容",
    "No",
    "same-company",
    "用于确认排除项，不纳入相似度判断。",
  ],
  [
    "Batch 1",
    "\"奇妙的蛋生\" 野猴子文化 妈妈",
    "https://news.cyol.com/gb/articles/2021-05/19/content_9oj4pTaGq.html",
    "纪录片《奇妙的蛋生》：什么是“正确”的生育观",
    "news.cyol.com",
    "野猴子文化相关主创作品",
    "Excluded - same company",
    "同团队既往相关议题作品",
    "No",
    "same-company",
    "仅作背景识别。",
  ],
  [
    "Batch 2",
    "品牌 妈妈 纪录片 群像 案例",
    "https://www.digitaling.com/projects/245930.html",
    "纪录片《了不起的妈妈》：多样女性的白描刻画",
    "digitaling.com",
    "Tencent 腾讯",
    "Included",
    "",
    "Yes",
    "case evidence",
    "用于比较议题结构、群像和女性主体表达。",
  ],
  [
    "Batch 2",
    "HBN 成为 一个 母亲 案例",
    "https://socialbeta.com/campaign/20887",
    "HBN 走进「一个」母亲的生活",
    "socialbeta.com",
    "HBN",
    "Included",
    "",
    "Yes",
    "case evidence",
    "用于比较真实纪录与被忽视母亲群体叙事。",
  ],
  [
    "Batch 2",
    "Babycare 别叫我妈妈 案例",
    "https://socialbeta.com/campaign/20916",
    "Babycare 母亲节给妈妈请个假",
    "socialbeta.com",
    "Babycare",
    "Included",
    "",
    "Yes",
    "case evidence",
    "用于比较“妈妈身份解绑”表达。",
  ],
  [
    "Batch 2",
    "Babycare 爸爸带娃 妈妈快乐 案例",
    "https://socialbeta.com/campaign/11331",
    "Babycare 为妈妈送上「爸爸带娃」的礼物",
    "socialbeta.com",
    "Babycare",
    "Included",
    "",
    "Yes",
    "case evidence",
    "用于比较父职分担议题。",
  ],
  [
    "Batch 2",
    "袋鼠妈妈 真实 叙事 纪录片 新手妈妈",
    "https://www.digitaling.com/projects/351980.html",
    "袋鼠妈妈：从情感共鸣到品效双赢，以真实叙事重构用户连接",
    "digitaling.com",
    "Kangaroo Mommy 袋鼠妈妈",
    "Included",
    "",
    "Yes",
    "case evidence",
    "用于比较新手妈妈题材、明星专家配置和传播结构。",
  ],
  [
    "Batch 2",
    "华帝 新世相 假如母爱有形状",
    "https://www.digitaling.com/projects/66177.html",
    "华帝×新世相母亲节记录短片：假如母爱有形状",
    "digitaling.com",
    "华帝",
    "Candidate - not used",
    "更偏多城征集与物件叙事，非本次最强结构对照",
    "No",
    "reference",
    "可作视觉和征集机制灵感。",
  ],
  [
    "Batch 2",
    "Similac Sisterhood of Motherhood official",
    "https://www.id.abbott/media-center/news/supporting-the-sisterhood-of-motherhood.html",
    "Supporting the sisterhood of motherhood",
    "abbott.com",
    "Similac / Abbott",
    "Included",
    "",
    "Yes",
    "case evidence",
    "用于比较“不要互相评判妈妈”的母职支持叙事。",
  ],
  [
    "Batch 3",
    "观察式综艺 妈妈 品牌 案例",
    "https://www.digitaling.com/projects/139601.html",
    "爱他美首创母婴类观察式微综艺，打通全网流量的“莫比乌斯环”",
    "digitaling.com",
    "Aptamil 爱他美",
    "Included",
    "",
    "Yes",
    "case evidence",
    "用于比较观察式节目、明星专家妈妈团结构。",
  ],
  [
    "Batch 3",
    "职场妈妈 观察类 真人秀 案例",
    "https://www.digitaling.com/projects/182615.html",
    "《上班啦！妈妈》：职场妈妈成长观察类真人秀",
    "digitaling.com",
    "爱奇艺 / 沐光时代",
    "Included",
    "",
    "Yes",
    "case evidence",
    "用于比较“真人纪实 + 观察室”的节目结构。",
  ],
  [
    "Batch 3",
    "品牌化社会话题纪录片 妈妈 案例",
    "https://www.digitaling.com/projects/24132.html",
    "Zespri 佳沛：重返职场的妈妈，她们真的很辛苦！",
    "digitaling.com",
    "Zespri 佳沛",
    "Included",
    "",
    "Yes",
    "case evidence",
    "用于比较多角色女性、职场妈妈和社会议题纪录片打法。",
  ],
];

function colLetter(n) {
  let s = "";
  let x = n;
  while (x > 0) {
    const m = (x - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    x = Math.floor((x - 1) / 26);
  }
  return s;
}

function padRows(rows) {
  const width = Math.max(...rows.map((r) => r.length));
  return rows.map((r) => {
    const out = [...r];
    while (out.length < width) out.push("");
    return out;
  });
}

function writeRows(sheet, startRow, rows) {
  const padded = padRows(rows);
  const width = padded[0].length;
  const endRow = startRow + padded.length - 1;
  const range = `${colLetter(1)}${startRow}:${colLetter(width)}${endRow}`;
  sheet.getRange(range).values = padded;
  return { endRow, width, range };
}

function styleSheet(sheet, lastColLetter) {
  sheet.getRange(`A:${lastColLetter}`).format.wrapText = true;
  sheet.getRange(`A1:${lastColLetter}3`).format.font.bold = true;
  sheet.getRange(`A1:${lastColLetter}3`).format.fill.color = "#F7FAFC";
}

function styleHeaderRow(sheet, rowNumber, lastColLetter) {
  const header = sheet.getRange(`A${rowNumber}:${lastColLetter}${rowNumber}`);
  header.format.font.bold = true;
  header.format.fill.color = "#D9EAF7";
}

function writeTitleBlock(sheet, title, subtitle, note) {
  sheet.getRange("B1").values = [[title]];
  sheet.getRange("B2").values = [[subtitle]];
  if (note) sheet.getRange("B3").values = [[note]];
  sheet.getRange("B1").format.font.bold = true;
  sheet.getRange("B1").format.font.size = 16;
  sheet.getRange("B2:B3").format.font.size = 11;
  sheet.getRange("B1:B3").format.wrapText = true;
}

function applyTagColors(sheet, startRow, endRow, columnLetter) {
  for (let row = startRow; row <= endRow; row += 1) {
    const cell = sheet.getRange(`${columnLetter}${row}`);
    const value = cell.values?.[0]?.[0] ?? "";
    if (String(value).includes("高相似风险")) {
      cell.format.fill.color = "#FDE2E2";
    } else if (String(value).includes("需优化")) {
      cell.format.fill.color = "#FFF1CC";
    } else if (String(value).includes("较新颖")) {
      cell.format.fill.color = "#DDF3E4";
    }
  }
}

const workbook = Workbook.create();

const summary = workbook.worksheets.add("执行摘要");
writeTitleBlock(
  summary,
  "执行摘要 - 整体评估和优先级建议",
  "基于用户提供PDF与其他品牌公开案例的创意相似度审查；已排除同项目/同团队公开资料，不纳入查重评分。",
  `排除名单：${exclusionList.join(" / ")}`
);
const summaryFields = [
  ["项目名称", proposalName],
  ["提案主体", proposalOwner],
  [
    "核心判断",
    "整体为中相似风险。议题本身成立，但当前提案在“妈妈身份解绑 + 真实样本纪实 + 明星观察员 + 专家收束”的组合上，与多起公开品牌内容较为接近。",
  ],
  ["平均相似度", Number(weightedAverage)],
  ["高风险项数量", 3],
  ["需优化项数量", 4],
  ["较新颖项数量", 2],
  ["建议优先级", "先重构节目结构与品牌切口，再细化视觉、短视频与媒介扩散。"],
];
writeRows(summary, 5, summaryFields);
summary.getRange("A5:B12").format.wrapText = true;
summary.getRange("A5:A12").format.font.bold = true;
summary.getRange("A5:A12").format.fill.color = "#F4F7FB";
const summaryTable = writeRows(
  summary,
  15,
  [
    ["评估维度", "核心发现", "评分", "标签", "优先级", "下一步动作"],
    ...dimensionScores.map((r) => [r.dimension, r.finding, r.score, r.tag, r.priority, r.next]),
  ]
);
styleHeaderRow(summary, 15, colLetter(summaryTable.width));
summary.getRange("A:A").format.columnWidth = 18;
summary.getRange("B:B").format.columnWidth = 44;
summary.getRange("C:C").format.columnWidth = 10;
summary.getRange("D:D").format.columnWidth = 16;
summary.getRange("E:E").format.columnWidth = 12;
summary.getRange("F:F").format.columnWidth = 30;
applyTagColors(summary, 16, 21, "D");
summary.charts.add("bar", {
  title: "六维相似度评分",
  categories: dimensionScores.map((r) => r.dimension),
  series: [{ name: "评分", values: dimensionScores.map((r) => r.score) }],
  from: { row: 14, col: 7 },
  extent: { widthPx: 620, heightPx: 320 },
  barOptions: { direction: "column", grouping: "clustered", gapWidth: 70 },
  dataLabels: { showValue: true, position: "outEnd" },
  hasLegend: false,
  yAxis: { title: { text: "Score" }, majorGridlines: { fill: "#D9EAF7", style: "solid", width: 1 } },
});
styleSheet(summary, "L");

const extraction = workbook.worksheets.add("提案内容提取");
writeTitleBlock(
  extraction,
  "提案内容提取 - 高价值模块拆解",
  "只提取与节目创意、节目结构、人物机制、品牌合作和传播执行直接相关的内容。",
  "说明：媒介排期、预算结构、KPI等商业化信息在当前PDF中未清楚提供。"
);
const extractionTable = writeRows(
  extraction,
  5,
  [["模块", "提取内容", "策略意义", "创意价值", "缺口/备注", "标签"], ...extractionRows]
);
styleHeaderRow(extraction, 5, colLetter(extractionTable.width));
extraction.getRange("A:A").format.columnWidth = 20;
extraction.getRange("B:B").format.columnWidth = 40;
extraction.getRange("C:C").format.columnWidth = 24;
extraction.getRange("D:D").format.columnWidth = 24;
extraction.getRange("E:E").format.columnWidth = 22;
extraction.getRange("F:F").format.columnWidth = 14;
styleSheet(extraction, "F");

const cases = workbook.worksheets.add("相似案例研究");
writeTitleBlock(
  cases,
  "相似案例研究 - 外部公开案例对照",
  "仅纳入其他品牌/组织的公开案例；同项目、同团队、同公司资料一律排除，不作相似度证据。",
  ""
);
const casesTable = writeRows(
  cases,
  5,
  [["相似案例", "品牌/组织", "时间", "来源链接", "相似内容提取", "相似维度", "证据类型", "初步相似度", "可借鉴点"], ...similarCases]
);
styleHeaderRow(cases, 5, colLetter(casesTable.width));
cases.getRange("A:A").format.columnWidth = 24;
cases.getRange("B:B").format.columnWidth = 18;
cases.getRange("C:C").format.columnWidth = 12;
cases.getRange("D:D").format.columnWidth = 36;
cases.getRange("E:E").format.columnWidth = 40;
cases.getRange("F:F").format.columnWidth = 20;
cases.getRange("G:G").format.columnWidth = 14;
cases.getRange("H:H").format.columnWidth = 12;
cases.getRange("I:I").format.columnWidth = 28;
styleSheet(cases, "I");

const compare = workbook.worksheets.add("相似度对比");
writeTitleBlock(
  compare,
  "相似度对比 - 详细评分和风险标签",
  "评分为创意及结构相似度的工作判断，不构成法律意义上的抄袭、侵权或权利结论。",
  ""
);
const compareTable = writeRows(
  compare,
  5,
  [["提案元素", "外部相似案例", "重合点", "相似度评分", "标签", "风险说明", "修订建议", "来源"], ...similarityRows]
);
styleHeaderRow(compare, 5, colLetter(compareTable.width));
compare.getRange("A:A").format.columnWidth = 24;
compare.getRange("B:B").format.columnWidth = 26;
compare.getRange("C:C").format.columnWidth = 34;
compare.getRange("D:D").format.columnWidth = 12;
compare.getRange("E:E").format.columnWidth = 16;
compare.getRange("F:F").format.columnWidth = 30;
compare.getRange("G:G").format.columnWidth = 30;
compare.getRange("H:H").format.columnWidth = 34;
applyTagColors(compare, 6, 14, "E");
styleSheet(compare, "H");

const innovation = workbook.worksheets.add("创新分析");
writeTitleBlock(
  innovation,
  "创新分析 - 原创性判断",
  "识别值得保留的差异点、已被市场充分使用的成熟表达，以及当前提案最明显的创新缺口。",
  ""
);
const innovationTable = writeRows(
  innovation,
  5,
  [["创意元素", "原创性判断", "为什么新或不新", "市场参照", "改进潜力", "建议保留程度"], ...innovationRows]
);
styleHeaderRow(innovation, 5, colLetter(innovationTable.width));
innovation.getRange("A:A").format.columnWidth = 24;
innovation.getRange("B:B").format.columnWidth = 18;
innovation.getRange("C:C").format.columnWidth = 34;
innovation.getRange("D:D").format.columnWidth = 28;
innovation.getRange("E:E").format.columnWidth = 14;
innovation.getRange("F:F").format.columnWidth = 16;
styleSheet(innovation, "F");

const optimize = workbook.worksheets.add("优化方案");
writeTitleBlock(
  optimize,
  "优化方案 - 具体改进建议",
  "按策略模块给出可执行动作，优先处理高相似风险的结构问题，再优化表达和传播。",
  ""
);
const optimizeTable = writeRows(
  optimize,
  5,
  [["优化类别", "当前问题", "具体改进建议", "执行动作", "预期效果", "优先级"], ...optimizationRows]
);
styleHeaderRow(optimize, 5, colLetter(optimizeTable.width));
optimize.getRange("A:A").format.columnWidth = 20;
optimize.getRange("B:B").format.columnWidth = 26;
optimize.getRange("C:C").format.columnWidth = 30;
optimize.getRange("D:D").format.columnWidth = 24;
optimize.getRange("E:E").format.columnWidth = 22;
optimize.getRange("F:F").format.columnWidth = 12;
styleSheet(optimize, "F");

const revised = workbook.worksheets.add("修订创意方向");
writeTitleBlock(
  revised,
  "修订创意方向 - 降低相似度后的新方向",
  "目标是在保留妈妈主体性的前提下，把节目从“常规母职观察综艺”修订为更有方法论、可招商、可传播的内容IP。",
  ""
);
const revisedTable = writeRows(
  revised,
  5,
  [["模块", "原方案方向", "修订方向", "示例表达/玩法", "与查重风险的关系"], ...revisedDirectionRows]
);
styleHeaderRow(revised, 5, colLetter(revisedTable.width));
revised.getRange("A:A").format.columnWidth = 18;
revised.getRange("B:B").format.columnWidth = 24;
revised.getRange("C:C").format.columnWidth = 24;
revised.getRange("D:D").format.columnWidth = 30;
revised.getRange("E:E").format.columnWidth = 24;
styleSheet(revised, "E");

const risk = workbook.worksheets.add("风险评估");
writeTitleBlock(
  risk,
  "风险评估 - 最终风险等级",
  "最终风险为创意与执行相似度风险，不等同于版权、商标或其他法律意见。",
  ""
);
risk.getRange("A5:F5").values = [[
  "最终风险等级",
  "中相似风险",
  "建议动作",
  "优先重构节目机制、观察结构和品牌化切口，再做传播包装。",
  "评估日期",
  "2026-05-08",
]];
risk.getRange("A5:F5").format.font.bold = true;
risk.getRange("A5:F5").format.fill.color = "#FDE9D9";
const riskTable = writeRows(
  risk,
  8,
  [["风险维度", "风险等级", "评分", "证据摘要", "缓解措施", "责任建议"], ...riskRows]
);
styleHeaderRow(risk, 8, colLetter(riskTable.width));
risk.getRange("A:A").format.columnWidth = 18;
risk.getRange("B:B").format.columnWidth = 18;
risk.getRange("C:C").format.columnWidth = 10;
risk.getRange("D:D").format.columnWidth = 34;
risk.getRange("E:E").format.columnWidth = 26;
risk.getRange("F:F").format.columnWidth = 20;
styleSheet(risk, "F");

const urlSheet = workbook.worksheets.add("URL汇总");
writeTitleBlock(
  urlSheet,
  "URL汇总 - 搜索与证据记录",
  "记录被搜索、打开、纳入、排除或保留为候选的网页，便于复核和后续扩展。",
  ""
);
const urlTable = writeRows(
  urlSheet,
  5,
  [["Search Batch", "Query", "URL", "Page Title", "Source Domain", "Brand / Organization", "Include Status", "Exclusion Reason", "Used In Report", "Evidence Type", "Notes"], ...urlLogRows]
);
styleHeaderRow(urlSheet, 5, colLetter(urlTable.width));
urlSheet.getRange("A:A").format.columnWidth = 12;
urlSheet.getRange("B:B").format.columnWidth = 24;
urlSheet.getRange("C:C").format.columnWidth = 38;
urlSheet.getRange("D:D").format.columnWidth = 28;
urlSheet.getRange("E:E").format.columnWidth = 18;
urlSheet.getRange("F:F").format.columnWidth = 22;
urlSheet.getRange("G:G").format.columnWidth = 18;
urlSheet.getRange("H:H").format.columnWidth = 22;
urlSheet.getRange("I:I").format.columnWidth = 12;
urlSheet.getRange("J:J").format.columnWidth = 14;
urlSheet.getRange("K:K").format.columnWidth = 24;
styleSheet(urlSheet, "K");

await fs.mkdir(OUTPUT_DIR, { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(OUTPUT_FILE);

console.log(JSON.stringify({ output: OUTPUT_FILE, weightedAverage, finalRisk: "中相似风险" }, null, 2));
