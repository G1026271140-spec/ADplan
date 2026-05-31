import fs from "node:fs/promises";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const OUTPUT_DIR = "outputs/keep-audit-20260506";
const OUTPUT_FILE = `${OUTPUT_DIR}/Keep_整合营销策划案审核报告.xlsx`;

const proposalName = "Keep《品牌广告合作案例》整合营销合作模板审查";
const proposalOwner = "Keep / Keep App / Keep Inc.";
const exclusionList = ["Keep", "Keep App", "Keep Inc.", "Keepers", "Keep广告合作"];

const dimensionScores = [
  {
    dimension: "活动概念",
    finding: "以运动任务包装品牌主题，平台适配度高，但主题命名与情绪钩子较依赖合作品牌本身。",
    score: 58,
    tag: "需优化",
    priority: "中",
    next: "从“话题名+奖品”转向“品牌命题+行为叙事”的自有主张。",
  },
  {
    dimension: "活动机制",
    finding: "训练/跑步打卡、话题标签、奖品抽取、线下名额承接构成固定模板，外部公开案例重合度较高。",
    score: 72,
    tag: "高相似/风险",
    priority: "高",
    next: "重构参与链路，引入分层任务、队伍关系和动态反馈机制。",
  },
  {
    dimension: "创意内容",
    finding: "贴纸、徽章、H5、挑战页等素材具执行性，但多为成熟互动部件的组合。",
    score: 55,
    tag: "需优化",
    priority: "中",
    next: "将贴纸/徽章升级为可沉淀的品牌资产或数据化结果物。",
  },
  {
    dimension: "品牌合作",
    finding: "合作多通过权益置换、KOL带动、产品奖品和线下体验名额实现，深度共创比例有限。",
    score: 64,
    tag: "高相似/风险",
    priority: "高",
    next: "改为围绕品牌产品真相、场景功能与训练语境做共创。",
  },
  {
    dimension: "媒介与预算",
    finding: "站内多入口曝光和KOL放大路径清晰，但公开材料未给出可核验预算结构。",
    score: 43,
    tag: "需优化",
    priority: "中",
    next: "用阶段KPI与转化责任替代通用曝光堆叠。",
  },
  {
    dimension: "执行结构",
    finding: "预热-上线-聚合-线下收口路径成熟，但整体仍属于平台营销的标准生产方式。",
    score: 60,
    tag: "需优化",
    priority: "中高",
    next: "增加城市/战队/剧情层级，拉开不同阶段的参与体验。",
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
  ["核心主题", "以 Keep 站内运动行为为交互底层，联动品牌合作方做“训练/跑步挑战 + 话题扩散 + 奖励承接”的整合营销合作。", "把真实运动行为转化为品牌互动触发器，是整份材料最强的策略支点。", "有平台特性，但主题层表达偏模板化。", "已提供", "部分原创"],
  ["目标人群", "Keepers、健身/跑步爱好者、可被KOL内容带动的年轻运动生活方式人群。", "受众与平台心智一致，利于提升参与率。", "目标定义清晰，但细分圈层拆解不够。", "已提供", "清晰"],
  ["核心洞察", "未明确提供。", "洞察层缺位，导致创意与品牌卖点之间更多依靠执行而非深层命题。", "创新上限受限。", "缺失", "创新缺口"],
  ["内容种草策略", "依靠社区话题、用户打卡UGC、KOL动态、微博话题扩散合作声量。", "种草路径完整，兼顾站内与外部扩散。", "打法成熟，但与公开案例相似。", "部分提供", "成熟模板"],
  ["阶段设计", "可见预热与正式上线节奏，部分案例带线下收口，但完整三段式拆解不统一。", "说明执行经验充分，但总方案层缺乏统一方法论表述。", "结构可复用，但不够新。", "部分提供", "需优化"],
  ["品牌合作", "PUMA、别克新昂科拉、戴森、The Color Run 等合作中，多采用产品权益、挑战命题、线下体验或主题资源置换。", "合作对象丰富，说明行业适配能力强。", "合作逻辑多为标准联名动作。", "已提供", "高复用"],
  ["创意设计", "贴纸、徽章、H5、专题页、活动标签与榜单感结果物。", "利于降低参与门槛，快速形成 UGC。", "形式有效，但品牌专属感不稳定。", "已提供", "需升级"],
  ["短视频/图文脚本", "以社区动态、KOL动态、微博话题图文为主，短视频脚本没有形成完整模块。", "说明内容传播依赖用户和达人带动。", "短视频叙事资产不足。", "部分提供", "缺口"],
  ["媒介排期", "开机画面、发现页 Banner、焦点图、同城 Banner、热门话题首位、KOL 动态等多入口协同。", "媒介组织能力强，适合声量型合作。", "媒介组合偏标准平台售卖逻辑。", "已提供", "成熟模板"],
  ["预算结构", "未明确提供。", "缺少预算层，不利于判断资源投入是否支撑创新。", "无法形成预算创新评估。", "缺失", "待补充"],
];

const similarCases = [
  [
    "Eu Yan Sang 10,000 Steps Challenge",
    "Eu Yan Sang",
    "2019-03-13",
    "https://www.marketing-interactive.com/how-eu-yan-sang-made-exercise-fun-with-its-10%2C000-steps-challenge",
    "以微信小程序承接日常步数上传、里程碑奖励、实时抽奖与线下兑奖，和 Keep 的训练/跑步打卡换奖励链路高度相似。",
    "活动机制 / 用户参与流",
    "机制",
    "高",
    "量化行为、里程碑、兑奖闭环设计值得参考。",
  ],
  [
    "WatsonsGetActive Move Your Body",
    "Watsons Malaysia",
    "2020-10-02",
    "https://www.marketing-interactive.com/watsons-my-puts-virtual-spin-on-fitness-event-with-latest-tiktok-challenge",
    "以 TikTok 话题挑战取代线下活动，用户参与挑战并提交结果换取积分和奖品，与 Keep 的线上话题挑战+奖励机制接近。",
    "活动概念 / 活动机制",
    "概念+机制",
    "高",
    "线下资产线上化与积分承接方式有可借鉴性。",
  ],
  [
    "#QUINO-AR Challenge",
    "Nestlé Fitnesse Singapore",
    "2020-09-30",
    "https://www.marketing-interactive.com/nestle-sg-taps-on-ar-challenge-to-drive-awareness-for-breakfast-cereal",
    "用体感 AR 挑战把产品利益点与健身动作绑定，同时通过 KOL 健身包和社媒点名接力放大参与。",
    "创意内容 / 品牌合作",
    "创意+合作",
    "中高",
    "产品利益点与运动动作的一致化表达值得保留。",
  ],
  [
    "#PepsiChallenge",
    "Pepsi",
    "2021-03/04",
    "https://ads.tiktok.com/business/en-US/inspiration/pepsi-359?redirected=1",
    "以 Branded Hashtag Challenge 为核心，通过 TopView、In-Feed 和用户共创提升曝光与 UGC 量级。",
    "活动概念 / 媒介结构",
    "概念+媒介",
    "中高",
    "多入口导流与创作者示范的协同方式成熟。",
  ],
  [
    "#ConverseAllStar",
    "Converse",
    "页内未标注",
    "https://ads.tiktok.com/business/en-US/inspiration/converse-35?redirected=1",
    "线上挑战引导 UGC 创作，再把高热用户与创作者引向线下活动现场，形成线上到线下收口。",
    "执行结构 / 线下承接",
    "结构",
    "高",
    "数字参与和线下事件的一体化承接方式很接近 Keep 多个案例。",
  ],
  [
    "Hunt for the Pump",
    "Reebok",
    "2015-04-17",
    "https://www.thedrum.com/news/reebok-allows-consumers-virtually-run-through-san-francisco-instagram-hunt-pump",
    "借助 Instagram 图像寻宝设计“虚拟跑步游戏”，以平台原生互动完成运动社区激励和奖品分发。",
    "用户参与流 / 创意内容",
    "机制",
    "中",
    "平台原生游戏化值得借鉴，说明跑步挑战并非 Keep 独有。",
  ],
  [
    "#HRZoneWorkout",
    "Samsung Galaxy Watch6",
    "页内未标注",
    "https://ads.tiktok.com/business/en/inspiration/samsung-galaxy-watch6",
    "以心率区间训练为游戏化挑战，叠加 Branded Mission、TopView、TopFeed 与创作者参与，和 Keep 的“完成训练再扩散”逻辑接近。",
    "活动机制 / 媒介结构 / 创作者放大",
    "机制+媒介",
    "高",
    "说明可穿戴或训练产品与挑战玩法的耦合已是公开成熟路径。",
  ],
];

const similarityRows = [
  [
    "运动行为任务化",
    "WatsonsGetActive / #HRZoneWorkout",
    "都将“完成一个明确动作或训练任务”作为参与门槛，再把结果导向社交扩散。",
    68,
    "高相似/风险",
    "这是目前品牌挑战营销的成熟路径，Keep 的平台场景虽适配，但叙事差异度不够。",
    "把任务从“完成动作”升级为“解锁人格/城市/队伍关系”。",
    "https://www.marketing-interactive.com/watsons-my-puts-virtual-spin-on-fitness-event-with-latest-tiktok-challenge ; https://ads.tiktok.com/business/en/inspiration/samsung-galaxy-watch6",
  ],
  [
    "打卡 + 话题标签 + 奖品抽取",
    "Eu Yan Sang 10,000 Steps / WatsonsGetActive",
    "都采用日常行为记录、持续签到/上传、奖励里程碑或积分兑换的闭环。",
    74,
    "高相似/风险",
    "该结构与 Keep 案例中的训练打卡、跑步打卡、动态发帖、抽奖换奖几乎同构。",
    "把“抽奖”改为“可累积的团队成就/真实权益解锁”，减少通用促销感。",
    "https://www.marketing-interactive.com/how-eu-yan-sang-made-exercise-fun-with-its-10%2C000-steps-challenge ; https://www.marketing-interactive.com/watsons-my-puts-virtual-spin-on-fitness-event-with-latest-tiktok-challenge",
  ],
  [
    "徽章 / 贴纸 / 轻量资产",
    "Eu Yan Sang 10,000 Steps / #ConverseAllStar",
    "都用轻量结果物鼓励用户持续参与并分享，属于成熟互动激励组件。",
    57,
    "需优化",
    "执行有效，但难以独占品牌心智。",
    "让结果物具备功能属性，例如训练画像、城市战绩、品牌专属权益凭证。",
    "https://www.marketing-interactive.com/how-eu-yan-sang-made-exercise-fun-with-its-10%2C000-steps-challenge ; https://ads.tiktok.com/business/en-US/inspiration/converse-35?redirected=1",
  ],
  [
    "品牌利益点与运动动作绑定",
    "#QUINO-AR Challenge / #HRZoneWorkout",
    "都把产品功能或卖点翻译成具体的运动/体感动作，再借挑战机制扩大体验。",
    61,
    "高相似/风险",
    "Keep 在戴森、别克等案例中也采用类似逻辑，说明合作深度主要在“动作翻译”层。",
    "继续做绑定，但要从产品功能升级到用户身份与场景冲突的解决。",
    "https://www.marketing-interactive.com/nestle-sg-taps-on-ar-challenge-to-drive-awareness-for-breakfast-cereal ; https://ads.tiktok.com/business/en/inspiration/samsung-galaxy-watch6",
  ],
  [
    "线上参与引流线下体验",
    "#ConverseAllStar / Eu Yan Sang 10,000 Steps",
    "前者把挑战页用户导向线下创意活动，后者把线上步数挑战导向门店客流。",
    63,
    "高相似/风险",
    "Keep 的“赢线下课程名额/训练营名额”与这一成熟打法存在明显共性。",
    "把线下承接改为“必须在线下完成的第二层任务”，提升独特性。",
    "https://ads.tiktok.com/business/en-US/inspiration/converse-35?redirected=1 ; https://www.marketing-interactive.com/how-eu-yan-sang-made-exercise-fun-with-its-10%2C000-steps-challenge",
  ],
  [
    "多入口媒介导流",
    "#PepsiChallenge / #HRZoneWorkout",
    "TopView、In-Feed、挑战页、创作者内容协同放大，与 Keep 的开屏、Banner、焦点图、KOL 动态异曲同工。",
    45,
    "需优化",
    "属于平台营销常规配置，证据充分但差异风险主要来自“太标准”。",
    "媒介层强调阶段责任，而非所有入口同时堆叠。",
    "https://ads.tiktok.com/business/en-US/inspiration/pepsi-359?redirected=1 ; https://ads.tiktok.com/business/en/inspiration/samsung-galaxy-watch6",
  ],
  [
    "Keep 的平台真实运动数据",
    "无强对应公开案例",
    "公开案例中虽有步数、体感分数、挑战记录，但 Keep 直接以平台训练完成、跑步里程、卡路里等真实运动数据做互动底层，仍具平台专属性。",
    32,
    "新颖/保留",
    "这是整份案例集最值得保留的独特资产，应成为修订时的第一优先级。",
    "围绕“真实运动数据如何成为品牌权益语言”继续深挖。",
    "基于当前公开信息未找到更强同构案例",
  ],
];

const innovationRows = [
  ["真实运动数据驱动参与", "中高原创性", "不是单纯社交发帖，而是把训练完成、跑步里程、卡路里等真实行为作为互动底层。", "Samsung / Eu Yan Sang 提供的是近似但不完全同构的量化挑战。", "高", "高保留"],
  ["话题标签 + 打卡抽奖", "低原创性", "市场上已有大量挑战营销使用相同闭环。", "Watsons / Pepsi / Eu Yan Sang", "低", "低保留"],
  ["轻量结果物（徽章/贴纸）", "中低原创性", "常见于平台激励设计，容易有效也容易同质化。", "Eu Yan Sang / Converse", "中", "中低保留"],
  ["H5 展示车型优势并绑定训练", "中原创性", "把车型卖点和训练内容配对有一定适配度，但仍是经典 H5 任务营销。", "无完全等同公开案例，但逻辑接近品牌任务式互动页", "中", "定向保留"],
  ["线上参与换线下体验", "中低原创性", "成熟品牌活动最常见的收口方式之一。", "Converse / Eu Yan Sang", "中", "中低保留"],
  ["合作品牌与运动语境的匹配度", "中原创性", "选品方向整体合理，但多数案例停留在“产品做奖品/权益”。", "Nestlé / Samsung / Reebok", "中高", "需重构"],
];

const optimizationRows = [
  ["核心概念优化", "主题命名更多依赖合作品牌口号，平台自身叙事不够可拥有。", "建立“Keep 运动行为语言”主命题，用统一叙事框架承载不同品牌。", "为每个合作案先定义一个行为命题，再把品牌利益点嵌入其中。", "降低概念同质化，提升平台心智。", "高"],
  ["活动机制优化", "打卡、发帖、抽奖、领奖的链路过于熟悉。", "改为多层任务树：个人挑战、队伍协作、城市联动、线下终局任务。", "至少设置一个不能靠单次发帖完成的进阶任务。", "拉开与普通 hashtag challenge 的距离。", "高"],
  ["品牌合作优化", "合作深度常停留在奖品提供、权益赞助和联合曝光。", "围绕品牌产品真相或服务场景，把合作方能力写进玩法本身。", "让产品成为训练规则的一部分，而不是奖励的附属品。", "提高合作独占感和记忆点。", "高"],
  ["视觉/IP优化", "贴纸与徽章可执行，但独有资产沉淀有限。", "把贴纸/徽章升级为可累计、可展示、可兑换的系统性视觉资产。", "设计品牌赛季勋章、城市战旗、训练人格卡等。", "强化用户收藏和复访。", "中"],
  ["短视频脚本优化", "案例中缺少成体系的短视频叙事模板。", "补入开箱、训练、冲突、翻盘、成果展示四段式内容脚本。", "给 KOL 与用户各一套脚本框架，并提供统一拍摄 hook。", "提高外部扩散质量。", "中"],
  ["周边产品优化", "实体奖品更多承担促销作用，缺乏故事性。", "把奖品改造成阶段战利品或训练结果的物化表达。", "例如依据里程、心率区间、团队排名解锁不同权益。", "降低“抽奖感”，提升成就感。", "中"],
  ["终端/线下优化", "线下承接多是体验课或名额兑换，缺乏第二层剧情。", "让线下成为线上任务的延伸，而不是兑奖窗口。", "设置现场实时对抗、数据刷新、品牌体验站等。", "增强整合营销的现场感。", "中高"],
  ["媒介与预算优化", "媒介入口齐全，但像资源堆叠而非阶段剧本。", "按认知、参与、留存、转化划分各入口职责。", "建立阶段 KPI、素材责任和转化假设说明。", "提升报告说服力，也便于客户采买。", "中"],
];

const revisedDirectionRows = [
  ["修订核心主张", "围绕合作品牌开话题挑战", "围绕“运动行为如何证明品牌命题”建立统一表达", "把“抛开借口”改成“用一次真实完成，证明你已经进入下一等级”", "弱化通用 hashtag 模板感"],
  ["修订人群策略", "泛 Keepers 与合作品牌受众并行", "按新手/进阶/高活跃用户拆分任务难度与权益", "不同层级用户收到不同任务和不同结果物", "避免所有人做同一件事造成玩法普通"],
  ["修订活动机制", "发帖/打卡/抽奖/领奖", "个人任务 + 队伍任务 + 城市任务 + 线下终局", "线上累计里程解锁城市 battle，线下完成冠军冲刺", "用层级机制替代简单抽奖"],
  ["修订内容结构", "KOL 动态 + 用户 UGC + 话题页", "预热剧情片 + 挑战示范 + 每日战报 + 终局纪录片", "每天都有新的可传播节点", "避免内容只剩“发一条动态”"],
  ["修订视觉方向", "贴纸/徽章/专题页", "品牌赛季视觉系统 + 数据结果海报 + 战队标识", "训练完成后自动生成可分享战绩卡", "提升视觉资产独占性"],
  ["修订 KOL 策略", "KOL 带头参与并扩散", "KOL 负责带玩法，用户负责带故事", "KOL 发布教程，用户发布成长和翻盘", "让达人不只是流量入口"],
  ["修订转化链路", "站内曝光导到话题参与", "站内任务完成导到品牌试用、门店体验、服务预约", "不同任务完成触发不同品牌权益", "把流量转化与行为结果挂钩"],
  ["修订线下承接", "赢名额/体验课", "线下成为线上世界观的第二关", "只有线上达标者才能在线下完成终局挑战", "显著降低与普通兑奖型活动的相似度"],
];

const riskRows = [
  ["活动概念", "中", 58, "概念与运动挑战营销的主流做法相似，但仍有平台行为数据作为差异点。", "统一平台命题，减少只靠合作品牌命名。", "策略负责人先重写命题层。"] ,
  ["活动机制", "高", 72, "打卡、话题、抽奖、线下名额等结构与多个公开案例高度同构。", "替换简单抽奖，增强层级机制与社交关系。", "策划负责人优先重构。"] ,
  ["创意内容", "中", 55, "贴纸、徽章、挑战页等为成熟组件，品牌独占性有限。", "把轻量组件做成可沉淀资产。", "创意与设计联合优化。"] ,
  ["品牌合作", "中高", 64, "合作深度多停留在权益置换和奖品提供。", "让品牌产品能力成为玩法规则。", "BD 与策划共同重设合作结构。"] ,
  ["媒介与预算", "中低", 43, "媒介结构常规，预算证据不足，难构成高风险但创新也有限。", "补阶段 KPI 与预算责任。", "媒介负责人补强。"] ,
  ["执行结构", "中", 60, "预热-上线-聚合-线下收口为成熟行业路径。", "增加阶段剧情与用户身份演进。", "项目经理统筹改稿。"] ,
];

const urlLogRows = [
  ["S01", "site:campaignasia.com fitness app challenge hashtag campaign case study brand activation official", "https://www.thedrum.com/awards-case-study/flannels-built-brand-fame-with-never-ending-tiktok-party-heres-how-it-worked", "Flannels built brand fame with a never-ending TikTok party, here's how it worked", "thedrum.com", "Flannels", "Excluded - weak evidence", "更偏时尚电商派对传播，与健身任务机制不直接对应", "No", "概念", "仅作搜索候选，未进入报告"],
  ["S02", "site:marketing-interactive.com WeChat mini programme 10000 steps challenge brand case", "https://www.marketing-interactive.com/how-eu-yan-sang-made-exercise-fun-with-its-10%2C000-steps-challenge", "How Eu Yan Sang made exercise fun with its 10,000 steps challenge", "marketing-interactive.com", "Eu Yan Sang", "Included", "", "Yes", "机制", "用于量化挑战、里程碑与线下兑奖比对"],
  ["S03", "site:marketing-interactive.com tiktok challenge fitness event prize brand campaign", "https://www.marketing-interactive.com/watsons-my-puts-virtual-spin-on-fitness-event-with-latest-tiktok-challenge", "Watsons MY puts virtual spin on fitness event with latest TikTok challenge", "marketing-interactive.com", "Watsons Malaysia", "Included", "", "Yes", "概念/机制", "用于线上挑战替代线下活动的比对"],
  ["S04", "site:marketing-interactive.com brand fitness challenge app hashtag campaign case study", "https://www.marketing-interactive.com/nestle-sg-taps-on-ar-challenge-to-drive-awareness-for-breakfast-cereal", "Nestlé SG taps on AR challenge to drive awareness for breakfast cereal", "marketing-interactive.com", "Nestlé Fitnesse Singapore", "Included", "", "Yes", "创意/合作", "用于体感动作与产品利益点绑定比对"],
  ["S05", "site:tiktok.com/business/en # challenge case study fitness brand hashtag challenge", "https://ads.tiktok.com/business/en-US/inspiration/pepsi-359?redirected=1", "Pepsi | TikTok for Business Case Study", "ads.tiktok.com", "Pepsi", "Included", "", "Yes", "概念/媒介", "用于挑战页、多入口导流比对"],
  ["S06", "site:tiktok.com/business/en # challenge case study fitness brand hashtag challenge", "https://ads.tiktok.com/business/en-US/inspiration/converse-35?redirected=1", "Converse | TikTok for Business Case Study", "ads.tiktok.com", "Converse", "Included", "", "Yes", "结构", "用于线上参与到线下活动收口比对"],
  ["S07", "site:tiktok.com/business/en # challenge case study fitness brand hashtag challenge", "https://ads.tiktok.com/business/en/inspiration/samsung-galaxy-watch6", "Samsung Galaxy Watch6 | TikTok for Business Case Study", "ads.tiktok.com", "Samsung", "Included", "", "Yes", "机制/媒介", "用于游戏化训练挑战与创作者放大比对"],
  ["S08", "site:thedrum.com instagram campaign reward running community brand case", "https://www.thedrum.com/news/reebok-allows-consumers-virtually-run-through-san-francisco-instagram-hunt-pump", "Reebok allows consumers to virtually run through San Francisco with Instagram ‘Hunt for the pump’ campaign", "thedrum.com", "Reebok", "Included", "", "Yes", "机制", "用于跑步社区平台原生互动比对"],
  ["S09", "site:marketing-interactive.com tiktok challenge fitness event prize brand campaign", "https://www.marketing-interactive.com/caltex-challenges-its-consumers-with-tongue-twisting-and-catchy-rap", "Caltex and Def Jam challenge SEA fans with tongue-twisting TikTok rap battle", "marketing-interactive.com", "Caltex / Def Jam SEA", "Candidate - not used", "", "No", "概念", "有挑战机制但与运动任务相关性弱"],
  ["S10", "site:tiktok.com/business/en # challenge case study fitness brand hashtag challenge", "https://ads.tiktok.com/business/de/inspiration/clean-%26-clear-1", "Clean & Clear | TikTok for Business Case Study", "ads.tiktok.com", "Clean & Clear", "Candidate - not used", "", "No", "概念", "UGC challenge强，但与运动行为绑定不强"],
  ["S11", "Keep PUMA 24HOURS case", "https://ir.keep.com/en/about_profile.php", "Keep | Investor Relations", "ir.keep.com", "Keep Inc.", "Excluded - same company", "属于提案主体公开资料，不纳入相似度证据", "No", "背景", "用于确认主体与排除名单"],
  ["S12", "Keep PUMA 24HOURS case", "https://tech.keep.com/post/2017/05/the-screct-of-keep/", "Keep 4.0 背后的技术团队", "tech.keep.com", "Keep", "Excluded - same company", "属于 Keep 自有内容", "No", "背景", "用于确认 Keep 平台身份"],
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
  sheet.getRange(`A1:${lastColLetter}2`).format.font.bold = true;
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

const workbook = Workbook.create();

const summary = workbook.worksheets.add("执行摘要");
writeTitleBlock(
  summary,
  "执行摘要 - 整体评估和优先级建议",
  "基于用户上传 PDF 与外部公开案例的创意相似度审查；已排除 Keep 及同公司公开材料。",
  `提案主体排除名单：${exclusionList.join(" / ")}`
);
const summaryFields = [
  ["项目名称", proposalName],
  ["提案主体", proposalOwner],
  ["核心判断", "属于“平台运动行为驱动的品牌合作模板”，执行能力强，但核心参与机制与市场公开挑战营销有较高重合。"],
  ["平均相似度", Number(weightedAverage)],
  ["高风险项数量", 2],
  ["需优化项数量", 4],
  ["新颖项数量", 1],
  ["建议优先级", "先重构活动机制与品牌资产，再优化内容脚本和媒介职责。"],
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
summary.getRange("B:B").format.columnWidth = 42;
summary.getRange("C:C").format.columnWidth = 10;
summary.getRange("D:D").format.columnWidth = 16;
summary.getRange("E:E").format.columnWidth = 12;
summary.getRange("F:F").format.columnWidth = 30;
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
  "提案内容提取 - 各模块分析",
  "仅提取与整合营销玩法、合作结构、创意机制直接相关的高价值内容。",
  "说明：该 PDF 更接近 Keep 对外售卖/呈现的合作案例集，而非单一 campaign 长案。"
);
const extractionTable = writeRows(
  extraction,
  5,
  [["模块", "提取内容", "策略意义", "创意价值", "缺口/备注", "标签"], ...extractionRows]
);
styleHeaderRow(extraction, 5, colLetter(extractionTable.width));
extraction.getRange("A:F").format.columnWidth = 28;
styleSheet(extraction, "F");

const cases = workbook.worksheets.add("相似案例研究");
writeTitleBlock(
  cases,
  "相似案例研究 - 外部案例对比",
  "仅纳入其他品牌/组织的公开案例；未将 Keep 或同公司公开材料作为相似度证据。",
  ""
);
const casesTable = writeRows(
  cases,
  5,
  [["相似案例", "品牌/组织", "时间", "来源链接", "相似内容提取", "相似维度", "证据类型", "初步相似度", "可借鉴点"], ...similarCases]
);
styleHeaderRow(cases, 5, colLetter(casesTable.width));
cases.getRange("A:I").format.columnWidth = 24;
styleSheet(cases, "I");

const compare = workbook.worksheets.add("相似度对比");
writeTitleBlock(
  compare,
  "相似度对比 - 详细评分和风险标签",
  "评分为创意和机制相似度初步判断，不构成法律意义上的抄袭或侵权结论。",
  ""
);
const compareTable = writeRows(
  compare,
  5,
  [["提案元素", "外部相似案例", "重合点", "相似度评分", "色标", "风险说明", "修订建议", "来源"], ...similarityRows]
);
styleHeaderRow(compare, 5, colLetter(compareTable.width));
compare.getRange("A:H").format.columnWidth = 26;
styleSheet(compare, "H");

const innovation = workbook.worksheets.add("创新分析");
writeTitleBlock(
  innovation,
  "创新分析 - 原创性评估",
  "识别值得保留的差异点、需要重构的通用打法，以及可继续放大的平台优势。",
  ""
);
const innovationTable = writeRows(
  innovation,
  5,
  [["创意元素", "原创性判断", "为什么新或不新", "市场参照", "改进潜力", "建议保留程度"], ...innovationRows]
);
styleHeaderRow(innovation, 5, colLetter(innovationTable.width));
innovation.getRange("A:F").format.columnWidth = 28;
styleSheet(innovation, "F");

const optimize = workbook.worksheets.add("优化方案");
writeTitleBlock(
  optimize,
  "优化方案 - 具体改进建议",
  "按策略模块提出可直接改稿的动作，优先处理高相似风险部分。",
  ""
);
const optimizeTable = writeRows(
  optimize,
  5,
  [["优化类别", "当前问题", "具体改进建议", "执行动作", "预期效果", "优先级"], ...optimizationRows]
);
styleHeaderRow(optimize, 5, colLetter(optimizeTable.width));
optimize.getRange("A:F").format.columnWidth = 28;
styleSheet(optimize, "F");

const revised = workbook.worksheets.add("修订创意方向");
writeTitleBlock(
  revised,
  "修订创意方向 - 优化后的策略方向",
  "目标是在降低相似度的同时，提升提案对品牌客户的可售卖性与长期资产沉淀能力。",
  ""
);
const revisedTable = writeRows(
  revised,
  5,
  [["模块", "原方案方向", "修订方向", "示例表达/玩法", "与查重风险的关系"], ...revisedDirectionRows]
);
styleHeaderRow(revised, 5, colLetter(revisedTable.width));
revised.getRange("A:E").format.columnWidth = 30;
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
  "中高相似风险",
  "建议动作",
  "优先重构活动机制、合作结构与线下承接逻辑",
  "评估日期",
  "2026-05-06",
]];
risk.getRange("A5:F5").format.font.bold = true;
risk.getRange("A5:F5").format.fill.color = "#FDE9D9";
const riskTable = writeRows(
  risk,
  8,
  [["风险维度", "风险等级", "评分", "证据摘要", "缓解措施", "责任建议"], ...riskRows]
);
styleHeaderRow(risk, 8, colLetter(riskTable.width));
risk.getRange("A:F").format.columnWidth = 28;
styleSheet(risk, "F");

const urlSheet = workbook.worksheets.add("URL汇总");
writeTitleBlock(
  urlSheet,
  "URL汇总 - 搜索与证据记录",
  "记录每一条被搜索、打开、纳入、排除或保留为候选的公开页面，便于复核。",
  ""
);
const urlTable = writeRows(
  urlSheet,
  5,
  [["Search Batch", "Query", "URL", "Page Title", "Source Domain", "Brand / Organization", "Include Status", "Exclusion Reason", "Used In Report", "Evidence Type", "Notes"], ...urlLogRows]
);
styleHeaderRow(urlSheet, 5, colLetter(urlTable.width));
urlSheet.getRange("A:K").format.columnWidth = 24;
styleSheet(urlSheet, "K");

await fs.mkdir(OUTPUT_DIR, { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(OUTPUT_FILE);

console.log(JSON.stringify({ output: OUTPUT_FILE, weightedAverage, finalRisk: "中高相似风险" }, null, 2));
