import fs from "node:fs/promises";
import { Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const OUTPUT_DIR = "outputs/meituan-afternoon-tea-audit-20260510";
const OUTPUT_FILE = `${OUTPUT_DIR}/meituan_afternoon_tea_audit_report.xlsx`;

const proposalName = "美团外卖下午茶 H5";
const proposalOwner = "美团外卖";
const auditDate = "2026-05-10";
const exclusionList = ["美团", "美团外卖", "Meituan", "美团点评", "美团外卖下午茶"];

const dimensionScores = [
  ["核心概念", "借《奇葩说》语气包装下午茶消费场景，方向清晰，但“综艺金句+食品品类”已有成熟范式。", 58, "需优化", "中", "把主题从借势节目话术升级为美团外卖可长期沉淀的下午茶消费资产。"],
  ["活动机制", "“奇葩金句 PK + 观众评选”是典型 H5 投票互动，参与门槛低但机制不够独特。", 66, "高相似风险", "高", "增加点单任务、多人拼单、办公室战队或优惠解锁，让投票直接连接交易。"],
  ["创意内容", "用选手人设对应咖啡、奶茶、甜点、小吃、水果，具备娱乐性，但高度依赖外部 IP 与已有段子风格。", 63, "高相似风险", "高", "减少复刻选手口吻，转为用户生成办公室下午茶金句或商品人格化卡牌。"],
  ["品牌合作", "提案只呈现《奇葩说》IP/选手资源，没有明确商家、茶饮、甜点品牌合作权益。", 45, "需优化", "中", "补齐商家联名套餐、定制券包、城市下午茶榜单和门店资源包。"],
  ["媒体预算", "未明确提供排期、预算、投放渠道和 KPI。", 28, "资料不足", "中", "补充站内入口、微信传播、微博话题、KOL 转发和转化指标。"],
  ["执行结构", "18 页内容主要是概念、人物与金句示例，缺少预热、上线、扩散、转化、复盘的完整链路。", 55, "需优化", "中", "按 H5 发布节奏重组为预热造梗、PK 拉票、下单转化、榜单沉淀四段。"],
];

const weightedAverage = (
  dimensionScores[0][2] * 0.25 +
  dimensionScores[1][2] * 0.25 +
  dimensionScores[2][2] * 0.2 +
  dimensionScores[3][2] * 0.1 +
  dimensionScores[4][2] * 0.1 +
  dimensionScores[5][2] * 0.1
).toFixed(1);

const extractionRows = [
  ["项目名称", "美团外卖下午茶 H5", "明确项目载体和转化入口。", "适合轻量传播，但不是完整整合营销案。", "slide 1", "明确"],
  ["背景说明", "下午茶源于英国，已演变为现代休闲习惯；在中国随餐饮文化融合逐渐流行。", "给下午茶场景提供生活方式背景。", "背景正确但偏泛，未形成品牌专属洞察。", "slide 3", "背景"],
  ["目标人群", "1-2 线城市白领是下午茶主力消费人群，需求包括放松、补充、偷闲、聊天，并关注八卦、娱乐、明星、话题。", "用户画像与办公下午茶场景匹配。", "人群清楚，但缺少细分场景和消费触发。", "slide 5", "可保留"],
  ["核心概念", "借《奇葩说》的奇葩品牌 Slogan 能力，为下午茶做娱乐化包装。", "以综艺语气降低外卖下午茶传播门槛。", "轻巧，但过度依赖外部 IP 调性。", "slide 7", "需优化"],
  ["活动机制", "利用《奇葩说》选手，举办“下午茶 + 美团外卖奇葩金句 PK”，由观众评选最具人气金句。", "用投票制造互动与二次传播。", "H5 投票范式成熟，需绑定点单转化。", "slide 8-10", "高相似风险"],
  ["人物商品映射", "姜思达对应咖啡，范湉湉对应奶茶，马薇薇对应甜点，颜如晶对应小吃，肖骁对应水果。", "让品类获得人格化记忆点。", "有趣，但与综艺口播广告、达人美食人设营销接近。", "slide 11", "高相似风险"],
  ["视觉风格", "仅写明“视觉风格参考”，未清楚提供 KV、交互样式或品牌资产规则。", "说明已有视觉方向意图。", "缺少可审计的原创视觉资产。", "slide 12", "未明确提供"],
  ["文案示例", "每位选手都有改写金句，如咖啡、奶茶、甜点、小吃、水果相关段子。", "形成可传播素材库。", "多数依赖节目人物口吻和既有梗，品牌自有表达偏弱。", "slide 13-17", "需重写"],
  ["行动号召", "“快来美团外卖，点份下午茶吧！”", "完成 H5 到下单的口头导流。", "缺少优惠、入口、页面路径和转化闭环。", "slide 18", "需补充"],
  ["媒介排期", "未明确提供。", "影响执行评估。", "需补充微信、微博、站内 banner、Push、KOL、复盘指标。", "未提供", "未明确提供"],
  ["预算结构", "未明确提供。", "影响商业可行性。", "需拆分 IP 授权、H5 开发、媒介、奖品、优惠券和达人费用。", "未提供", "未明确提供"],
];

const similarCases = [
  ["百度外卖 H5 盘点：吃饭啊，可真不是一个简单事儿", "Web", "百度外卖", "2017", "https://www.digitaling.com/projects/24263.html", "同为外卖平台以 H5 承载“吃”的情绪、测试、互动与魔性文案。", "外卖 H5 / 食品文案 / 社交分享", "强", 62, "可借鉴其从声音、情怀、爱情、态度等不同切口拆分 H5，而不是只靠单一综艺 IP。"],
  ["饿了么“下午三点的职场人”下午茶专场", "Web", "饿了么", "2021", "https://www.4anet.com/p/da89109487b54ec1", "同为外卖平台切入白领下午茶，用名人状态、职场痛点、站内活动和直播承接。", "下午茶场景 / 白领洞察 / 外卖转化", "强", 70, "下午茶不只做娱乐梗，需要补充职场疲惫、社交、福利和站内转化链路。"],
  ["《奇葩说》的 16 句广告语", "Web", "《奇葩说》赞助品牌", "2017", "https://www.digitaling.com/articles/36138.html", "《奇葩说》已形成花式口播、品牌 Slogan 改写和年轻化表达的成熟商业范式。", "综艺金句 / 花式口播 / 品牌表达", "强", 75, "若继续使用奇葩式金句，需创造美团外卖自有句式，避免只像节目广告语延展。"],
  ["六大品牌追投《奇葩说》", "Web", "美特斯邦威、莫斯利安等", "2015", "https://www.adquan.com/article/29639", "品牌将节目经典语录、Logo、口播、Mini talk 与衍生品结合，说明该 IP 的商业化套路很成熟。", "综艺 IP 深度合作 / 语录衍生", "强", 68, "需证明本 H5 与既有赞助植入不同，而不是再次把节目语气套到品牌商品上。"],
  ["抖音生服 IP《心动一日店长主理人计划》", "Local", "抖音生活服务", "2025/2026", "local://5d9c8e2d3f0df918#chunk-3", "明星吃货人设、暖胃大 PK、金句段子合集、美食门派挑战，与本案“选手人设+美食金句 PK”高度接近。", "明星人设 / 美食 PK / UGC 金句", "强", 78, "高风险参考，需把金句 PK 改成点单任务或办公室战队机制。"],
  ["剪映模板创作大赛招商手册", "Local", "剪映/抖音", "2026", "local://994642720572ec42#chunk-2", "活动 H5、话题页、用户参与任务、分享完成任务、奖项公布形成完整互动链路。", "H5 互动链路 / 用户任务 / 奖励", "中", 55, "本案应补充 H5 入口、分享、下单、奖励、榜单沉淀。"],
  ["快手铁力运动会招商方案", "Local", "快手", "2026", "local://e2b7c47aa2052d89#chunk-2", "粉丝通过投票、预约、带话题发片为主播加 buff，高票影响后续权益。", "投票 PK / 粉丝拉票 / 线上热度影响结果", "中", 57, "投票机制应与真实权益、下单券或办公室团队福利绑定。"],
  ["快手 IP《好鲜的小城》招商方案", "Local", "快手", "2026", "local://1e75dc6d8d9b005a#chunk-1", "以美食为核心做微综艺、地域食材、互动游戏和品牌电商转化。", "美食微综艺 / 食材人格化 / 品牌转化", "中", 50, "可借鉴“内容 IP + 食品场景 + 电商转化”的完整结构。"],
];

const similarityRows = [
  ["奇葩金句 PK", "抖音生服 IP《心动一日店长主理人计划》", "都是明星/达人围绕美食造梗、金句段子合集、PK 或挑战传播。", 78, "高相似风险", "该机制在美食娱乐营销里已有高度近似表达。", "改成“办公室下午茶辩题赛”：用户提交真实办公室难题，点单后获得立场卡和优惠券。", "local://5d9c8e2d3f0df918#chunk-3"],
  ["借《奇葩说》口播语气做 Slogan", "《奇葩说》的 16 句广告语", "节目本身已以花式口播和品牌广告语改写闻名。", 75, "高相似风险", "继续复用节目语言会显得像赞助口播二创。", "建立美团外卖下午茶自有句式，如“3 点这口，替我发言”。", "https://www.digitaling.com/articles/36138.html"],
  ["白领下午茶消费场景", "饿了么“下午三点的职场人”", "同为外卖平台、都市白领、下午三点疲惫/偷闲/社交场景。", 70, "高相似风险", "平台与场景高度重叠，若只讲白领疲惫不够区隔。", "把竞争点放到“多人拼下午茶”和“办公室关系修复”而不是单人解压。", "https://www.4anet.com/p/da89109487b54ec1"],
  ["H5 投票评选", "剪映模板创作大赛招商手册", "H5 活动页、话题页、用户任务、分享与奖励链路均为成熟模式。", 55, "需优化", "机制通用，不构成高风险，但当前提案不够完整。", "补齐报名、投票、下单、裂变、兑奖和复盘指标。", "local://994642720572ec42#chunk-2"],
  ["外卖平台“吃”的 H5 表达", "百度外卖 H5 盘点", "同类平台用 H5 将吃拆成声音、情怀、爱情、态度等主题。", 62, "高相似风险", "外卖 H5 食物文案赛道已有多个成熟玩法。", "从单次 H5 转为可持续“下午茶人格测试/榜单/套餐”的复合阵地。", "https://www.digitaling.com/projects/24263.html"],
  ["人物与产品一一对应", "快手 IP《好鲜的小城》", "都把食品品类和人物/场景进行内容化绑定。", 50, "需优化", "相似点在结构，不在具体表达。", "为咖啡、奶茶、甜点等建立美团自有标签和商家权益。", "local://1e75dc6d8d9b005a#chunk-1"],
  ["《奇葩说》IP 合作", "六大品牌追投《奇葩说》", "该节目商业合作早已覆盖口播、植入、语录、衍生品等。", 68, "高相似风险", "本案若无新增玩法，会落入既有 IP 商业化模式。", "明确美团外卖独有动作：站内搜索彩蛋、下午茶券包、商家套餐榜。", "https://www.adquan.com/article/29639"],
  ["视觉风格参考", "资料不足", "提案未给出具体 KV、交互和页面视觉。", 30, "资料不足", "无法判断视觉相似度，但存在原创资产缺口。", "补充至少 3 套 KV、按钮状态、投票页、结果页、下单页。", "source_meituan_afternoon_tea.pptx"],
];

const innovationRows = [
  ["“下午茶 + 奇葩说金句”组合", "中等原创", "组合轻巧，能快速理解，但核心资产属于外部综艺 IP。", "《奇葩说》赞助广告语、百度外卖 H5", "中", "保留但重写"],
  ["白领下午茶洞察", "低原创", "白领疲惫、偷闲、聊天是行业常见洞察。", "饿了么下午三点的职场人", "高", "重构"],
  ["人物对应品类", "中等原创", "选手与品类映射有记忆点，但仍是人设营销常见方法。", "抖音心动一日店长主理人计划", "中", "改造成用户可参与卡牌"],
  ["H5 投票 PK", "低原创", "H5 投票、拉票、榜单是高频互动机制。", "剪映模板大赛、快手铁力运动会", "高", "必须强化交易闭环"],
  ["视觉/IP", "创新缺口", "只写“视觉风格参考”，缺少自有符号。", "未形成可比证据", "高", "新增"],
  ["商家合作与转化", "创新缺口", "未明确合作商家、券包、权益和 KPI。", "外卖平台下午茶营销", "高", "新增"],
];

const optimizationRows = [
  ["核心概念优化", "过度依赖《奇葩说》语气。", "将主张改为“下午三点，嘴替开麦”，让美团外卖成为办公室情绪和点单的连接器。", "产出统一主张、3 条副标题、5 类商品话术模板。", "增强品牌自有表达。", "高"],
  ["活动机制优化", "投票 PK 与下单转化分离。", "用户投票前后绑定“下单立场券”，办公室可组队支持咖啡党/奶茶党/甜点党。", "H5 增加组队、券包、分享助力、订单解锁榜单。", "把互动热度转为订单。", "高"],
  ["IP 合作优化", "选手只是文案素材。", "把选手角色变成“下午茶嘴替官”，每人只负责一个真实职场下午茶辩题。", "每个辩题搭配一个套餐和一个短视频切条。", "减少照搬节目口播感。", "高"],
  ["视觉/IP 优化", "缺少自有视觉资产。", "设计“下午茶辩论桌”KV：桌面分成咖啡席、奶茶席、甜点席等，用户点单即入席。", "补充首页、投票页、结果页、券包页、分享卡。", "形成可沉淀视觉符号。", "中"],
  ["内容传播优化", "只有金句，没有传播节奏。", "做“每日一题”短内容：今天下午茶该不该 AA、奶茶算不算续命、甜点是不是工位刚需。", "微博/微信/站内 Push 同步，KOL 用真实办公室场景演绎。", "提高连续传播能力。", "中"],
  ["商家合作优化", "未见商家权益。", "设置城市下午茶商家榜、品牌套餐、办公室多人券和商家共创金句。", "拉 5 类商家做套餐命名和优惠池。", "提升商业可执行性。", "高"],
  ["媒介 KPI 优化", "缺少预算与指标。", "拆分 PV、UV、分享率、投票率、券领取率、下单转化率、客单价和复购。", "新增一页媒介预算与 KPI 表。", "便于复盘和招商。", "中"],
];

const revisedDirectionRows = [
  ["修订核心主张", "奇葩说下午茶金句 PK", "下午三点，嘴替开麦", "“今天不想开会，先让奶茶替我发言。”", "从外部节目口吻转向平台自有场景语。"],
  ["修订人群策略", "1-2 线城市白领", "办公室小组与工位社交", "按“加班党、摸鱼党、社恐党、分享党”分配套餐。", "减少泛白领表达。"],
  ["修订活动机制", "观众评选人气金句", "点单立场战队", "下单咖啡支持“清醒派”，下单甜点支持“治愈派”。", "将投票与订单绑定。"],
  ["修订内容结构", "选手改写金句", "真实职场下午茶辩题", "用户投稿辩题，达人/选手只做点评。", "降低对节目原文案的依赖。"],
  ["修订视觉方向", "视觉风格参考", "辩论桌 + 品类席位 + 外卖骑手送达", "H5 首页像一张办公室辩论桌，商品是席位道具。", "形成原创页面资产。"],
  ["修订转化链路", "快来点份下午茶", "投票后领取对应品类券包", "结果页展示附近可点商家和多人拼单按钮。", "补齐交易闭环。"],
];

const riskRows = [
  ["核心概念", "中高", 58, "综艺金句与食品外卖结合已是成熟营销语言。", "重写品牌自有主张。", "策略/文案"],
  ["活动机制", "高", 66, "金句 PK、H5 投票、观众评选均为常见互动机制。", "绑定下单任务和办公室组队。", "产品/运营"],
  ["创意内容", "高", 63, "人设对应食品品类与达人美食人设营销接近。", "改为用户生成内容和商品卡牌。", "创意/内容"],
  ["品牌合作", "中", 45, "未明确合作商家和套餐权益。", "补充商家榜、券包、联名套餐。", "商务/运营"],
  ["媒体预算", "低到中", 28, "资料未提供，暂不能判断相似度。", "补充预算与 KPI。", "媒介"],
  ["执行结构", "中", 55, "现有内容像创意草案，缺少完整活动链路。", "按四阶段重组。", "项目管理"],
];

const urlLogRows = [
  ["L1", "Local", "Balanced Local Search", "下午茶 H5 金句 PK 投票 外卖 活动 案例", "local://5d9c8e2d3f0df918#chunk-3", "抖音【生服IP】明星营销《心动一日店长主理人计划》 招商方案.pptx", "local_cases", "抖音生活服务", "Included", "", "Yes", "Local excerpt", "明星美食人设、暖胃 PK、金句段子合集。"],
  ["L2", "Local", "Balanced Local Search", "综艺 IP 联名 外卖 下午茶 品牌互动 H5 投票", "local://994642720572ec42#chunk-2", "2026剪映模板大赛招商手册.pptx", "local_cases", "剪映/抖音", "Included", "", "Yes", "Local excerpt", "H5、话题页、任务、分享和奖项链路。"],
  ["L3", "Local", "Balanced Local Search", "下午茶 H5 金句 PK 投票 外卖 活动 案例", "local://e2b7c47aa2052d89#chunk-2", "20260408-快手铁力运动会招商方案.pdf", "local_cases", "快手", "Included", "", "Yes", "Local excerpt", "粉丝投票、预约、话题发片影响后续权益。"],
  ["L4", "Local", "Balanced Local Search", "产品 人设 对应 咖啡 奶茶 甜点 小吃 水果 社交传播 案例", "local://1e75dc6d8d9b005a#chunk-1", "快手IP【路野】备货-好鲜的小城招商方案.pdf", "local_cases", "快手", "Included", "", "Yes", "Local excerpt", "美食微综艺、食材溯源、互动游戏和电商转化。"],
  ["L5", "Local", "Balanced Local Search", "奇葩说 选手 人设 品牌 Slogan 金句 营销 H5", "local://a0c4f382906acc22#chunk-2", "金鹰卡通智趣游戏综艺《超能学院》2026年招商方案.pdf", "local_cases", "金鹰卡通", "Candidate - not used", "", "No", "Local snippet", "节目角色与产品场景植入相关，但食品下午茶相关性较弱。"],
  ["L6", "Local", "Balanced Local Search", "产品 人设 对应 咖啡 奶茶 甜点 小吃 水果 社交传播 案例", "local://04d4468effdb4b18#chunk-3", "20260312-2026情绪疗愈「五感」洞察.pdf", "local_cases", "艺恩", "Candidate - not used", "", "No", "Local snippet", "能支持下午茶/美食情绪洞察，但不是案例。"],
  ["L7", "Local", "Balanced Local Search", "综艺 IP 联名 外卖 下午茶 品牌互动 H5 投票", "local://b9d585caa99e58ea#chunk-13", "湖南广电2026年度平台营销通案.pptx", "local_cases", "湖南广电", "Excluded - weak evidence", "", "No", "Local snippet", "综艺 IP 衍生但非食品/外卖互动。"],
  ["W1", "Web", "Balanced Web Search", "外卖 下午茶 营销 H5 案例", "https://www.digitaling.com/projects/24263.html", "百度外卖H5盘点：吃饭啊，可真不是一个简单事儿", "digitaling.com", "百度外卖", "Included", "", "Yes", "Public web", "外卖 H5 与食物互动表达。"],
  ["W2", "Web", "Balanced Web Search", "饿了么 下午茶 H5 营销 案例", "https://www.4anet.com/p/da89109487b54ec1", "饿了么豪气打造“下午茶”专场", "4anet.com", "饿了么", "Included", "", "Yes", "Public web", "下午茶、职场人、粉丝互动和站内转化。"],
  ["W3", "Web", "Balanced Web Search", "奇葩说 品牌营销 slogan 案例", "https://www.digitaling.com/articles/36138.html", "《奇葩说》的16句广告语", "digitaling.com", "《奇葩说》赞助品牌", "Included", "", "Yes", "Public web", "综艺花式口播和品牌广告语范式。"],
  ["W4", "Web", "Balanced Web Search", "品牌 奇葩说 金句 营销 H5 案例", "https://www.adquan.com/article/29639", "六大品牌追投《奇葩说》", "adquan.com", "《奇葩说》赞助品牌", "Included", "", "Yes", "Public web", "节目商业合作、经典语录与衍生合作。"],
  ["W5", "Web", "Balanced Web Search", "综艺 IP 联名 食品 饮料 人设 营销 案例", "https://awards.suqin.org.cn/html/currentcase2017/neirong/jiemuw/2017/0726/936.html", "黑黑乳特约《梦想的声音》IP综艺整合营销", "awards.suqin.org.cn", "黑黑乳", "Candidate - not used", "", "No", "Public web", "综艺 IP 到电商闭环，可作为泛参考。"],
  ["W6", "Web", "Balanced Web Search", "综艺 IP 联名 食品 饮料 人设 营销 案例", "https://www.foodaily.com/articles/34658", "饮品品牌联名营销观察报告2023", "foodaily.com", "Foodaily/红餐", "Candidate - not used", "", "No", "Public web", "饮品 IP 联名趋势背景，不直接评分。"],
  ["W7", "Web", "Balanced Web Search", "肯德基 奇葩说 营销 金句", "https://adtm.cnad.com/html/article/2016/0129/201601291731001502052.shtml", "广告逆袭了？且看《奇葩说》如何征服金主", "cnad.com", "KFC/奇葩说", "Candidate - not used", "", "No", "Public web", "同 IP 口播与食品品牌关联，页面只作候选记录。"],
  ["W8", "Web", "Balanced Web Search", "美团外卖 下午茶 案例", "https://www.digitaling.com/projects/190357.html", "美团外卖：嗲到家了，魔都五星级移动下午茶！", "digitaling.com", "美团外卖", "Excluded - same company", "同品牌/同公司", "No", "Public web", "同品牌下午茶营销，仅记录排除，不纳入评分。"],
];

function colLetter(n) {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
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
  sheet.getRange(`A${startRow}:${colLetter(width)}${endRow}`).values = padded;
  return { endRow, width };
}

function title(sheet, main, sub, note = "") {
  sheet.getRange("B1").values = [[main]];
  sheet.getRange("B2").values = [[sub]];
  if (note) sheet.getRange("B3").values = [[note]];
  sheet.getRange("B1").format.font.bold = true;
  sheet.getRange("B1").format.font.size = 16;
  sheet.getRange("B1:B3").format.wrapText = true;
  sheet.getRange("A1:K3").format.fill.color = "#F7FAFC";
}

function header(sheet, row, width) {
  const r = sheet.getRange(`A${row}:${colLetter(width)}${row}`);
  r.format.font.bold = true;
  r.format.fill.color = "#D9EAF7";
}

function widths(sheet, values) {
  values.forEach((w, i) => {
    sheet.getRange(`${colLetter(i + 1)}:${colLetter(i + 1)}`).format.columnWidth = w;
  });
}

function common(sheet, lastCol) {
  sheet.getRange(`A:${lastCol}`).format.wrapText = true;
  sheet.getRange(`A:${lastCol}`).format.verticalAlignment = "top";
}

function tagColors(sheet, start, end, col) {
  for (let r = start; r <= end; r += 1) {
    const cell = sheet.getRange(`${col}${r}`);
    const v = String(cell.values?.[0]?.[0] ?? "");
    if (v.includes("高相似")) cell.format.fill.color = "#FDE2E2";
    else if (v.includes("需优化")) cell.format.fill.color = "#FFF1CC";
    else if (v.includes("资料不足")) cell.format.fill.color = "#E8EEF7";
  }
}

const workbook = Workbook.create();

const summary = workbook.worksheets.add("执行摘要");
title(summary, "执行摘要 - 整体评估和优先级建议", "基于用户提供的 PPTX、本地案例库与公开网页证据的创意相似度审计；已排除美团/美团外卖同品牌案例。", `排除名单：${exclusionList.join(" / ")}`);
writeRows(summary, 5, [
  ["项目名称", proposalName],
  ["提案主体", proposalOwner],
  ["核心判断", "整体为中高相似风险。主要风险不在单句文案，而在“热门综艺 IP + 人设食品映射 + 金句 PK + H5 投票”的成熟组合方式。"],
  ["加权平均相似度", Number(weightedAverage)],
  ["高风险项数量", 3],
  ["需优化项数量", 2],
  ["资料不足项数量", 1],
  ["本地/网页证据比例", "4 个本地纳入案例 / 4 个网页纳入案例，最终证据基本保持 1:1。"],
  ["建议优先级", "先重构机制和转化链路，再改写金句文案和视觉包装。"],
]);
summary.getRange("A5:A13").format.font.bold = true;
summary.getRange("A5:A13").format.fill.color = "#F4F7FB";
const summaryTable = writeRows(summary, 16, [["评估维度", "核心发现", "评分", "标签", "优先级", "下一步动作"], ...dimensionScores]);
header(summary, 16, summaryTable.width);
widths(summary, [18, 46, 10, 16, 12, 38, 4, 4, 4, 4, 4, 4]);
tagColors(summary, 17, 22, "D");
summary.charts.add("bar", {
  title: "六维相似度评分",
  categories: dimensionScores.map((r) => r[0]),
  series: [{ name: "评分", values: dimensionScores.map((r) => r[2]) }],
  from: { row: 15, col: 7 },
  extent: { widthPx: 620, heightPx: 320 },
  barOptions: { direction: "column", grouping: "clustered", gapWidth: 70 },
  dataLabels: { showValue: true, position: "outEnd" },
  hasLegend: false,
});
common(summary, "L");

const extraction = workbook.worksheets.add("提案内容提取");
title(extraction, "提案内容提取 - 各模块分析", "只提取与营销创意、活动机制、用户参与和转化直接相关的内容；缺失项标记为“未明确提供”。");
const extractionTable = writeRows(extraction, 5, [["模块", "提取内容", "策略意义", "创意价值", "缺口/备注", "标签"], ...extractionRows]);
header(extraction, 5, extractionTable.width);
widths(extraction, [18, 44, 28, 30, 24, 14]);
common(extraction, "F");

const cases = workbook.worksheets.add("相似案例研究");
title(cases, "相似案例研究 - 本地与公开案例对比", "默认按本地案例库与公开网络案例 1:1 检索；仅使用其他品牌/组织案例进行相似度判断。");
const casesTable = writeRows(cases, 5, [["相似案例", "来源类型", "品牌/组织", "时间", "来源链接/本地文件ID", "相似内容提取", "相似维度", "证据类型", "初步相似度", "可借鉴点"], ...similarCases]);
header(cases, 5, casesTable.width);
widths(cases, [26, 12, 18, 10, 38, 42, 24, 12, 12, 34]);
common(cases, "J");

const compare = workbook.worksheets.add("相似度对比");
title(compare, "相似度对比 - 详细评分和风险标签", "评分为创意/机制相似度的初步工作判断，不构成法律意义上的抄袭、侵权或权利结论。");
const compareTable = writeRows(compare, 5, [["提案元素", "相似案例", "重合点", "相似度评分", "标签", "风险说明", "修订建议", "来源"], ...similarityRows]);
header(compare, 5, compareTable.width);
widths(compare, [24, 28, 36, 12, 16, 34, 36, 38]);
tagColors(compare, 6, 13, "E");
common(compare, "H");

const innovation = workbook.worksheets.add("创新分析");
title(innovation, "创新分析 - 原创性评估", "识别值得保留的差异点、需要重构的通用表达和当前提案的创新缺口。");
const innovationTable = writeRows(innovation, 5, [["创意元素", "原创性判断", "为什么新或不新", "市场参照", "改进潜力", "建议保留程度"], ...innovationRows]);
header(innovation, 5, innovationTable.width);
widths(innovation, [24, 16, 38, 28, 12, 16]);
common(innovation, "F");

const optimize = workbook.worksheets.add("优化方案");
title(optimize, "优化方案 - 具体改进建议", "按策略模块提出可执行调整动作，优先处理高相似风险的机制问题。");
const optimizeTable = writeRows(optimize, 5, [["优化类别", "当前问题", "具体改进建议", "执行动作", "预期效果", "优先级"], ...optimizationRows]);
header(optimize, 5, optimizeTable.width);
widths(optimize, [18, 28, 36, 34, 24, 10]);
common(optimize, "F");

const revised = workbook.worksheets.add("修订创意方向");
title(revised, "修订创意方向 - 优化后的策略方向", "用于在降低相似度的同时提升 H5 的可执行性、转化效率和品牌资产沉淀。");
const revisedTable = writeRows(revised, 5, [["模块", "原方案方向", "修订方向", "示例表达/玩法", "与查重风险的关系"], ...revisedDirectionRows]);
header(revised, 5, revisedTable.width);
widths(revised, [18, 28, 28, 38, 30]);
common(revised, "E");

const risk = workbook.worksheets.add("风险评估");
title(risk, "风险评估 - 最终风险等级", "最终风险为创意和执行相似度风险，不等同于版权、商标或其他法律意见。");
risk.getRange("A5:F5").values = [["最终风险等级", "中高相似风险", "建议动作", "重构活动机制与转化链路，补充自有视觉和商家权益。", "评估日期", auditDate]];
risk.getRange("A5:F5").format.font.bold = true;
risk.getRange("A5:F5").format.fill.color = "#FDE9D9";
const riskTable = writeRows(risk, 8, [["风险维度", "风险等级", "评分", "证据摘要", "缓解措施", "责任建议"], ...riskRows]);
header(risk, 8, riskTable.width);
widths(risk, [18, 14, 10, 38, 34, 18]);
common(risk, "F");

const urlSheet = workbook.worksheets.add("URL汇总");
title(urlSheet, "URL汇总 - 检索与证据记录", "记录本地 MCP 命中、公开网页、候选项与同品牌排除项，便于复核。");
const urlTable = writeRows(urlSheet, 5, [["Search Batch", "Source Type", "Search Stage", "Query", "URL / Local File ID", "Page Title / File Name", "Source Domain / Local Library", "Brand / Organization", "Include Status", "Exclusion Reason", "Used In Report", "Evidence Type", "Notes"], ...urlLogRows]);
header(urlSheet, 5, urlTable.width);
widths(urlSheet, [12, 12, 22, 30, 42, 34, 24, 22, 20, 18, 14, 16, 32]);
common(urlSheet, "M");

await fs.mkdir(OUTPUT_DIR, { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(OUTPUT_FILE);

console.log(JSON.stringify({ output: OUTPUT_FILE, weightedAverage, finalRisk: "中高相似风险" }, null, 2));
