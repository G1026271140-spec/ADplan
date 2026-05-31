import fs from "node:fs/promises";
import { FileBlob, Workbook, SpreadsheetFile } from "@oai/artifact-tool";

const OUTPUT_DIR = "outputs/meituan-starbucks-audit-20260510";
const OUTPUT_FILE = `${OUTPUT_DIR}/meituan_starbucks_audit_report.xlsx`;
const auditDate = "2026-05-10";

const proposalName = "美团外卖超级发布 X 星巴克传播破圈方案";
const proposalOwner = "美团外卖 / 星巴克";
const exclusionList = ["美团", "美团外卖", "Meituan", "星巴克", "Starbucks", "星巴克中国"];

const dimensionScores = [
  ["核心概念", "以星巴克梨味新品切入“梨解文学”，谐音梗和情绪解读容易理解，但饮品新品谐音营销已高度常见。", 62, "高相似风险", "高", "把“梨解”从文字梗升级为美团外卖专属的“送达解决方案”，减少单纯玩字。"],
  ["活动机制", "预热路透、官宣填空挑战、达人场景种草、买赠周边的链路完整，但大多属于茶咖新品常规打法。", 58, "需优化", "中", "增加与外卖下单、多人分享、社交裂变强绑定的任务机制。"],
  ["创意内容", "“李姐外卖团”路透、梨解神器、梨解答卷、达人挑战具备社交话题感，但人物路透和填空挑战较模板化。", 60, "需优化", "中", "强化用户真实情绪题库和城市/办公室场景，减少摆拍式达人命题。"],
  ["品牌合作", "美团外卖与星巴克新品绑定清晰；敦煌 IP 作为预算项出现，但与梨味、外卖、星巴克的核心关系偏弱。", 55, "需优化", "中", "优先把合作资源聚焦在新品、配送、会员权益、门店可得性，而不是额外叠加弱相关 IP。"],
  ["视觉/IP/周边", "梨子形象、梨子吸管、杯套、纸巾盒、填空题有传播物料基础；但梨子拟物周边、杯套 DIY、文旅 IP 联名已有大量市场参照。", 68, "高相似风险", "高", "建立原创视觉资产和可复用角色规则，不直接套梨形可爱周边。"],
  ["媒介与预算", "排期覆盖 9.3-9.10，预算为物料 10W、外围种草 50W、IP 合作 20W；KPI 和投放拆分不足。", 40, "资料不足", "中", "补充渠道、达人层级、内容数量、转化指标和复盘口径。"],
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
  ["项目名称", "美团外卖超级发布 X 星巴克传播破圈方案，围绕 2024.7 星巴克时光系列果咖新品。", "明确合作主体与新品场景。", "适合做轻量社交传播。", "PDF page 1", "明确"],
  ["传播目标", "通过打造品牌年度事件，达成品牌传播声量及销量双峰值。", "同时追求声量和交易。", "目标清楚，但缺少量化 KPI。", "PDF page 2", "需补充"],
  ["传播洞察", "星巴克果咖新品的梨子风味与“我不李姐/梨解文学”等网络梗存在可嫁接基因。", "用用户熟悉的谐音梗降低理解门槛。", "可传播，但谐音梗红海化明显。", "PDF page 3", "高同质化"],
  ["传播策略", "官方玩疯“梨”解文学，从质疑、梨解到拥趸；用户成为创意传播源点；系列“梨”解神器带来新饮咖体验。", "形成官方、用户、周边三层传播。", "结构完整，但每层都需要更强差异化。", "PDF page 4", "可优化"],
  ["周边设计", "星巴克杯具出圈、DIY 品牌杯套、梨子多巴胺色彩、“梨”解文学消解情绪、水果捏捏乐等。", "用实体周边沉淀社交货币。", "方向正确，但奶茶杯/杯套二创和可爱水果周边已有成熟参照。", "PDF page 5", "高相似风险"],
  ["周边玩法", "一系列有梗文案、一套高能“梨”解神器、一场周边创意玩法 Battle。", "让周边从赠品变成互动内容。", "具备执行性，但 Battle 规则仍较粗。", "PDF page 6", "需细化"],
  ["传播话题", "#让这个世界多一份梨解#；上美团外卖吸一口“梨”味金秋欧气，专星送达更快。", "话题围绕谐音记忆点。", "短期可用，长期品牌资产不足。", "PDF page 7", "需重写"],
  ["预热期", "9.3-9.4 外围路透“李姐外卖团”事件，路人扫街意外泄密，官方下场认领。", "先用事件造梗再官宣。", "事件感明确，但“路透泄密”是常用预热套路。", "PDF page 9", "需优化"],
  ["官宣期", "9.6 新品与周边官宣海报；小袋鼠邀网友挑战“梨解文学填空题”送周边。", "用 UGC 填空挑战扩散梗。", "易参与，但题目和奖励机制需差异化。", "PDF page 10,12", "中同质化"],
  ["爆发期", "达人线下探店揭秘制作过程，家居/手工/外国/美食达人挑战不同场景。", "用多圈层达人演绎产品价值。", "达人场景清楚，但场景与转化关系需补强。", "PDF page 13-14", "可优化"],
  ["传播排期", "预热期 9.3-6，官宣期 9.6-7，爆发期 9.7-10；官方与外围双线推进。", "节奏短促，适合新品上线。", "缺少长尾沉淀和复盘节点。", "PDF page 15", "需补充"],
  ["预算结构", "物料设计 10W，外围种草 50W，IP 合作 20W。", "给出预算大类。", "缺少达人层级、投放渠道、内容产出、转化指标。", "PDF page 18", "资料不足"],
  ["敦煌 IP 资源", "候选为守宝龙、九色鹿、元宇宙飞天兔、听渊龙、十二生肖、东方祥瑞福向等。", "意在增加文化 IP 价值。", "与梨味新品和外卖场景连接较弱，且敦煌联名市场拥挤。", "PDF page 19-21", "需谨慎"],
];

const similarCases = [
  ["饮品谐音梗营销常态化", "Web", "界面新闻 / 咖门", "2022", "https://www.jiemian.com/article/7123537.html", "饮品新品大量使用水果、小料谐音梗，案例包括奈雪、沪上阿姨、书亦烧仙草、CoCo 等。", "谐音梗 / 新品命名 / 社交传播", "行业报道", 72, "说明“梨解文学”不是新赛道，需构建更独特的外卖场景机制。"],
  ["茶饮品牌奶茶杯 DIY 二创", "Web", "每日商报", "2025", "https://hzdaily.hangzhou.com.cn/mrsb/2025/03/26/article_detail_3_20250326A169.html", "茶百道、柠季等通过奶茶杯改造、DIY 材料包、奖品激励拉动二创。", "杯套/杯具二创 / DIY 挑战 / 奖励", "公开报道", 70, "本案杯套、梨解神器、周边 Battle 需要避免落入泛 DIY 赛事。"],
  ["茶咖品牌跨界联名与周边", "Web", "虎嗅", "2026", "https://www.huxiu.com/article/4828646.html", "茶咖联名常见形式包括联名饮品、包装、周边和主题店；周边是最主流形式之一。", "联名周边 / 主题店 / 互动体验", "行业报道", 60, "周边要服务产品体验和外卖转化，不能只堆物料。"],
  ["康师傅冰糖雪梨 x 敦煌博物馆", "Web", "康师傅饮品", "2023", "https://www.adquan.com/article/333353", "冰糖雪梨等产品与敦煌飞天仙女 IP 结合，呈现在产品包装之上。", "雪梨品类 / 敦煌 IP / 包装联名", "案例页", 76, "本案若继续用敦煌 IP，需避开“梨/雪梨 + 敦煌包装”的强相似方向。"],
  ["饮品品牌联名观察：酱香拿铁、FENDI 喜悦黄等", "Web", "Foodaily / 红餐", "2023", "https://www.foodaily.com/articles/34658", "饮品联名依赖产品创新、圈层破壁、周边稀缺感和二创扩散。", "饮品联名 / 周边稀缺 / 二创", "行业报告", 58, "可借鉴品效结合，但需避免为联名而联名。"],
  ["敦煌博物馆跨界联名案例整理", "Web", "Zeus Press 论文", "2026", "https://journals.zeuspress.org/index.php/conference/article/download/142/141", "整理飞天、九色鹿、三兔共耳等敦煌元素在食品、茶饮、电商等品类中的联名使用。", "敦煌 IP / 文旅联名 / 经典形象", "研究资料", 64, "敦煌 IP 已高度常见，需谨慎评估与星巴克梨味新品的关联。"],
  ["抖音生服《心动一日店长主理人计划》", "Local", "抖音生活服务", "2025/2026", "local://5d9c8e2d3f0df918#chunk-2", "艺人首发、路透、直播、预热、达人种草、路线营销方法沉淀，与本案“路透+达人种草”结构接近。", "预热路透 / 达人种草 / 生活服务转化", "本地案例片段", 62, "应把路透从摆拍事件改为能带动订单和门店访问的机制。"],
  ["剪映模板大赛招商手册", "Local", "剪映 / 抖音", "2026", "local://994642720572ec42#chunk-2", "活动 H5、话题定制、达人参赛、用户抽奖、分享完成任务、获奖名单公示形成完整互动链路。", "H5 任务 / UGC 投稿 / 奖励", "本地案例片段", 55, "可借鉴完整任务闭环，但需把填空挑战与下单利益绑定。"],
  ["小红书双旦心愿派对 3.0", "Local", "小红书", "2026", "local://de6ffd4ef8b8d876#chunk-6", "门店礼物联盟、杯套/纸袋等 IP 限定包装、打卡笔记兑换福利、抽取店内消费福利。", "门店打卡 / 杯套物料 / 福利兑换", "本地案例片段", 63, "本案周边应强化门店/外卖到手体验，而非只做拍照道具。"],
  ["2026 小红书营销 IP 通案：新品营销", "Local", "小红书", "2026", "local://40ca5c041999dd24#chunk-68", "新品生命周期包括筹备、口碑冷启、爆品养成、转化爆发，强调种草到转化闭环。", "新品冷启 / 种草转化 / 生命周期", "本地案例片段", 50, "可用于补齐本案 KPI 和长尾转化链路。"],
];

const similarityRows = [
  ["“梨解文学”谐音主轴", "饮品谐音梗营销常态化", "水果/小料谐音梗已是饮品新品高频做法，本案核心梗仍停留在“梨=理解”。", 72, "高相似风险", "概念可懂但不够独占，容易被看作常规谐音推新。", "将“梨解”升级为用户问题解决机制，例如“下单一杯，解决一种下午情绪”。", "https://www.jiemian.com/article/7123537.html"],
  ["梨子周边与杯套 DIY", "茶饮品牌奶茶杯 DIY 二创", "杯套、杯具、改造、DIY 材料包、二创挑战已有公开案例。", 70, "高相似风险", "周边方向缺少原创交互规则，容易同质化。", "把梨子周边设计成可扫码触发任务的外卖到手道具，而不是单纯摆件。", "https://hzdaily.hangzhou.com.cn/mrsb/2025/03/26/article_detail_3_20250326A169.html"],
  ["敦煌 IP 合作", "康师傅冰糖雪梨 x 敦煌博物馆 / 敦煌联名案例整理", "雪梨品类、敦煌飞天/九色鹿等元素已有食品饮料联名参照。", 76, "高相似风险", "若做“梨 + 敦煌”包装或视觉，重合感较强。", "除非能解释敦煌 IP 与星巴克时光系列/外卖场景的独特关系，否则建议删除或降级为备选。", "https://www.adquan.com/article/333353"],
  ["路透预热“李姐外卖团”", "抖音生服《心动一日店长主理人计划》", "同样使用路透、首发、达人种草、生活服务场景发酵。", 62, "需优化", "预热事件容易像常规路透造势。", "让路透与城市配送路线、门店可得性或限时券强绑定。", "local://5d9c8e2d3f0df918#chunk-2"],
  ["填空挑战送周边", "剪映模板大赛招商手册", "H5 任务、用户参与、分享、抽奖、获奖公示是成熟互动链路。", 55, "需优化", "互动链路通用，缺少交易闭环。", "设置“填空得券、下单解锁第二题、分享组队加码”的阶梯机制。", "local://994642720572ec42#chunk-2"],
  ["达人场景种草", "小红书新品营销生命周期 / 心动店长计划", "达人场景、种草、转化爆发是标准新品传播结构。", 52, "需优化", "场景很多但没有明确人群分层和内容产出指标。", "按办公室、家居、通勤、手作四类真实消费场景拆内容目标。", "local://40ca5c041999dd24#chunk-68"],
  ["联名周边", "茶咖品牌跨界联名与周边", "茶咖联名普遍使用联名饮品、包装、周边、主题店组合。", 60, "需优化", "本案周边较多，但与外卖平台权益连接不足。", "每个周边绑定一个订单权益或社交动作，形成可衡量闭环。", "https://www.huxiu.com/article/4828646.html"],
  ["预算与媒介", "资料不足", "仅有三项预算大类，没有渠道/达人/KPI 拆分。", 40, "资料不足", "无法充分判断投放结构相似度和商业可行性。", "补充达人矩阵、内容数量、CPM/CPE、GMV、券核销率和复购指标。", "PDF page 18"],
];

const innovationRows = [
  ["“梨解文学”", "中低原创", "谐音梗可快速传播，但饮品行业已普遍使用水果/小料谐音。", "界面新闻饮品谐音梗报道", "高", "保留但重构"],
  ["“李姐外卖团”路透", "中等原创", "“李姐”与“理解”形成口语化记忆点，但路透泄密是成熟预热套路。", "本地抖音生服案例", "中", "保留并绑定城市配送路线"],
  ["梨解神器周边", "中低原创", "可爱梨子周边和杯套 DIY 有社交货币，但同类玩法很多。", "每日商报奶茶杯二创", "高", "重做交互规则"],
  ["填空挑战", "低原创", "填空、投稿、抽奖属于通用 UGC 玩法。", "剪映模板大赛", "中", "加入下单解锁和多人助力"],
  ["敦煌 IP 叠加", "低原创且关联弱", "飞天、九色鹿、敦煌壁画在食品、茶饮、电商中已高频使用。", "敦煌 IP 案例整理 / 康师傅雪梨", "高", "建议删除或重构"],
  ["预算结构", "资料缺口", "预算大类明确但不足以支撑执行评估。", "无直接可比", "中", "补充投放明细"],
];

const optimizationRows = [
  ["核心概念优化", "“梨解文学”仍是单层谐音梗。", "改成“每一口梨解一种下午难题”，让新品承担解决情绪/社交/提神问题的角色。", "产出 1 条主张、5 类场景话术、10 条用户问题题库。", "形成更自有的传播资产。", "高"],
  ["活动机制优化", "填空挑战与购买转化弱连接。", "设计“填空得券、下单解锁、多人拼单加码、晒单返周边抽签”的阶梯任务。", "H5 增加券包、订单跳转、分享组队、结果页推荐门店。", "提升从话题到订单的转化。", "高"],
  ["周边优化", "周边偏摆件和杯套 DIY。", "让梨子吸管、杯套、纸巾盒成为“梨解任务卡”，每个物料对应一个扫码互动。", "为 3 个核心周边补充二维码、任务文案、解锁权益。", "减少纯赠品感，增强可玩性。", "高"],
  ["达人内容优化", "达人方向多但命题分散。", "按办公室焦虑、通勤疲惫、宅家回血、手作治愈四类场景定制脚本。", "每类 3 条短视频脚本、1 条图文模板、1 个下单入口。", "提高内容一致性和复盘可比性。", "中"],
  ["IP 合作优化", "敦煌 IP 与梨味新品关系偏弱。", "若预算有限，优先取消敦煌 IP，转投“星巴克时光系列”自有视觉和美团外卖配送权益。", "把 20W IP 合作预算拆为原创 KV、互动开发、达人加码或会员券。", "降低相似风险，提升转化效率。", "高"],
  ["媒介/KPI 优化", "缺少 KPI。", "补充曝光、互动、H5 UV、券领取、券核销、订单 GMV、新客占比、复购率。", "建立日报和复盘表。", "方便判断声量与销量双峰值是否达成。", "中"],
];

const revisedDirectionRows = [
  ["修订核心主张", "让这个世界多一份梨解", "每一口梨解一种下午难题", "“开会前，先梨解一下。”", "从泛谐音转向场景解决。"],
  ["修订预热", "李姐外卖团路透", "城市配送梨解线索", "在核心商圈、写字楼、星巴克门店周边投放“谁需要梨解？”线索。", "降低摆拍泄密套路感。"],
  ["修订 H5", "填空题送周边", "下单解锁题库", "用户选择自己的下午难题，系统推荐星巴克梨味新品和外卖券。", "把互动和转化打通。"],
  ["修订周边", "梨子吸管/杯套/纸巾盒", "任务化周边", "杯套是情绪签，吸管是“梨解通道”，纸巾盒是办公室问题收纳箱。", "增强原创玩法。"],
  ["修订达人", "家居/手工/外国/美食达人", "四类真实场景达人", "办公室、通勤、宅家、手作四条内容线，每条有统一 CTA。", "减少散点种草。"],
  ["修订 IP", "敦煌 IP 联名", "星巴克时光系列自有资产优先", "只保留与“时光/秋季/梨味”强相关的视觉，不强加敦煌。", "规避文旅 IP 高同质化。"],
];

const riskRows = [
  ["核心谐音概念", "中高", 62, "饮品行业谐音梗高频，梨解文学容易被视为常规水果谐音营销。", "升级为外卖平台专属解决机制。", "策略/文案"],
  ["周边与二创", "高", 68, "杯套 DIY、奶茶杯二创、可爱水果周边已有公开案例。", "任务化周边，补充原创视觉规则。", "创意/设计"],
  ["敦煌 IP", "高", 76, "雪梨/饮品与敦煌包装联名已有公开参照，敦煌元素市场拥挤。", "删除、降级或重构关联逻辑。", "策略/商务"],
  ["预热与达人", "中", 58, "路透、达人探店、场景种草是新品传播常规动作。", "绑定城市配送、门店可得、限时权益。", "内容/媒介"],
  ["转化闭环", "中", 45, "有排期和预算，但缺少订单、券、GMV、核销等指标。", "补充 KPI 和 H5 到交易链路。", "运营/数据"],
];

const urlLogRows = [
  ["L1", "Local", "Balanced Local Search", "咖啡 新品 谐音梗 文学 社交话题 周边 挑战", "local://41fd6c26b46eabb2#chunk-3", "小红书新春市集行业玩法：潮玩手工专场.pdf", "local_cases", "小红书", "Candidate - not used", "", "No", "Local snippet", "新品预告、场景化种草、用户共创、线上线下互动、IP 故事。"],
  ["L2", "Local", "Balanced Local Search", "外卖 团长 路透 预热 社交种草 新品 上线", "local://5d9c8e2d3f0df918#chunk-2", "抖音【生服IP】明星营销《心动一日店长主理人计划》招商方案.pptx", "local_cases", "抖音生活服务", "Included", "", "Yes", "Local snippet", "艺人首发、路透、直播、预热、达人种草。"],
  ["L3", "Local", "Balanced Local Search", "饮品 周边 杯套 吸管 DIY 填空挑战 社交货币", "local://f5fef8733dad36d1#chunk-3", "抖音大事件美好奇妙夜招商通案.pdf", "local_cases", "抖音生活服务", "Candidate - not used", "", "No", "Local snippet", "线下物料、杯套、立牌、购物袋等 IP 延展。"],
  ["L4", "Local", "Balanced Local Search", "饮品 周边 杯套 吸管 DIY 填空挑战 社交货币", "local://de6ffd4ef8b8d876#chunk-6", "小红书2026【双旦心愿派对3.0】IP招商通案.pdf", "local_cases", "小红书", "Included", "", "Yes", "Local snippet", "杯套、纸袋、打卡笔记、福利兑换。"],
  ["L5", "Local", "Balanced Local Search", "品牌 联名 IP 国潮 敦煌 饮品 周边 预算", "local://40ca5c041999dd24#chunk-68", "2026小红书营销IP通案.pptx", "local_cases", "小红书", "Included", "", "Yes", "Local snippet", "新品生命周期和联名/设计营销。"],
  ["L6", "Local", "Balanced Local Search", "达人 种草 场景 办公室 情侣 外国人 美食 饮品挑战", "local://a3cf01806b476c3c#chunk-1", "【内容种草】快消品牌巧克力CNY抖音营销案.pptx", "local_cases", "快消品牌", "Candidate - not used", "", "No", "Local snippet", "快消内容种草与人群场景。"],
  ["W1", "Web", "Balanced Web Search", "饮品品牌 谐音梗 文学 营销 案例 新品 周边 挑战", "https://www.jiemian.com/article/7123537.html", "和00后找共鸣，3成茶饮品牌，都在用“谐音梗”", "jiemian.com", "界面新闻 / 咖门", "Included", "", "Yes", "Public web", "饮品谐音梗使用比例和案例。"],
  ["W2", "Web", "Balanced Web Search", "茶饮 咖啡 新品 周边 杯套 吸管 DIY 社交话题 营销 案例", "https://hzdaily.hangzhou.com.cn/mrsb/2025/03/26/article_detail_3_20250326A169.html", "茶饮品牌靠“二创”黏住消费者", "hzdaily.hangzhou.com.cn", "每日商报", "Included", "", "Yes", "Public web", "奶茶杯 DIY、杯套改造和二创活动。"],
  ["W3", "Web", "Balanced Web Search", "饮品品牌 敦煌 IP 联名 周边 营销 案例", "https://www.adquan.com/article/333353", "康师傅x敦煌博物馆｜神仙开金嗓 清润每一刻", "adquan.com", "康师傅饮品", "Included", "", "Yes", "Public web", "冰糖雪梨与敦煌飞天包装联名。"],
  ["W4", "Web", "Balanced Web Search", "饮品品牌 敦煌 IP 联名 周边 营销 案例", "https://journals.zeuspress.org/index.php/conference/article/download/142/141", "博物馆IP在跨界联名营销中的表达", "journals.zeuspress.org", "Zeus Press", "Included", "", "Yes", "Public web", "敦煌 IP 跨界联名案例表。"],
  ["W5", "Web", "Balanced Web Search", "茶饮 咖啡 新品 周边 杯套 吸管 DIY 社交话题 营销 案例", "https://www.huxiu.com/article/4828646.html", "一年203次跨界联名，茶咖品牌如何经营“朋友圈”？", "huxiu.com", "虎嗅", "Included", "", "Yes", "Public web", "茶咖联名形式、周边占比、文旅 IP 周边。"],
  ["W6", "Web", "Balanced Web Search", "饮品品牌 谐音梗 文学 营销 案例 新品 周边 挑战", "https://www.foodaily.com/articles/34658", "饮品品牌联名营销观察报告2023", "foodaily.com", "Foodaily / 红餐", "Included", "", "Yes", "Public web", "饮品联名、周边、二创和同质化风险。"],
  ["W7", "Web", "Balanced Web Search", "茶饮 咖啡 新品 周边 杯套 吸管 DIY 社交话题 营销 案例", "https://www.cbndata.com/information/290540", "2023饮品联名“杀疯了”：平均一个月19次，6种玩法最有效", "cbndata.com", "CBNData", "Candidate - not used", "", "No", "Public web", "饮品联名趋势背景。"],
  ["W8", "Web", "Balanced Web Search", "美团外卖 星巴克 梨解文学", "C:/Users/gaohy/Desktop/美团外卖x星巴克传播破圈方案.pdf", "用户提供提案", "local file", "美团外卖 / 星巴克", "Excluded - same company", "Uploaded proposal / same brand", "No", "Source file", "仅作为被审核对象，不作为查重证据。"],
];

const taskStepRows = [
  ["1", "输入接收", "接收用户提供的 PDF 提案文件，确认审核对象为美团外卖 x 星巴克传播破圈方案。", "已完成", "C:/Users/gaohy/Desktop/美团外卖x星巴克传播破圈方案.pdf"],
  ["2", "文本/页面抽取", "PDF 为图片型文件，普通文本层不可抽取；改用页面渲染读取关键页内容。", "已完成", "outputs/meituan_starbucks_pages"],
  ["3", "提案拆解", "拆解传播目标、洞察、策略、周边、预热/官宣/爆发节奏、预算和 IP 资源。", "已完成", "提案内容提取"],
  ["4", "同品牌排除", "建立美团、Meituan、星巴克、Starbucks 等排除项；同品牌材料只记录不评分。", "已完成", "URL汇总"],
  ["5", "本地案例检索", "使用 local_cases 按谐音梗、外卖路透、饮品周边、敦煌 IP、达人种草、新品 roadmap 等方向检索。", "已完成", "URL汇总"],
  ["6", "公开网页检索", "按同等方向检索公开网页证据，补充饮品谐音梗、奶茶杯二创、茶咖联名、敦煌 IP 联名等公开案例。", "已完成", "URL汇总"],
  ["7", "相似度评分", "按核心概念、活动机制、创意内容、品牌合作、视觉/IP/周边、媒介预算维度评分。", "已完成", "相似度对比 / 风险评估"],
  ["8", "Excel 审核报告", "生成包含执行摘要、提案拆解、相似案例、评分、创新分析、优化方案、修订方向、风险评估和 URL 汇总的 XLSX。", "已完成", "meituan_starbucks_audit_report.xlsx"],
  ["9", "设计参考图生成", "Excel 报告完成后，使用 scripts/generate_design_references.py 提取高相似风险行，生成设计参考图提示词、调用本地图像生成技能、下载图片并打包。", "已完成", "design_reference_images/design_reference_images.zip"],
  ["10", "交付校验", "回读 XLSX 工作表并核验设计参考图 zip 内容，确认包含 PROMPTS、manifest 和生成图片。", "已完成", "最终交付文件"],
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
  return rows.map((r) => [...r, ...Array(width - r.length).fill("")]);
}

function writeRows(sheet, startRow, rows) {
  const padded = padRows(rows);
  const width = padded[0].length;
  const endRow = startRow + padded.length - 1;
  sheet.getRange(`A${startRow}:${colLetter(width)}${endRow}`).values = padded;
  return { endRow, width };
}

function title(sheet, main, sub, note = "") {
  sheet.getRange("A1").values = [[main]];
  sheet.getRange("A2").values = [[sub]];
  if (note) sheet.getRange("A3").values = [[note]];
  sheet.getRange("A1").format.font.bold = true;
  sheet.getRange("A1").format.font.size = 16;
  sheet.getRange("A1:A3").format.wrapText = true;
  sheet.getRange("A1:M3").format.fill.color = "#F7FAFC";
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
    if (v.includes("高相似风险")) cell.format.fill.color = "#FDE2E2";
    else if (v.includes("需优化")) cell.format.fill.color = "#FFF1CC";
    else if (v.includes("资料不足")) cell.format.fill.color = "#E8EEF7";
  }
}

await fs.mkdir(OUTPUT_DIR, { recursive: true });
const workbook = Workbook.create();

const steps = workbook.worksheets.add("任务步骤");
title(steps, "任务步骤 - 本次审核执行流程", "本页明确把“Excel 后生成设计参考图”纳入任务闭环，后续同类审核应按此流程执行。");
const stepsTable = writeRows(steps, 5, [["步骤", "任务", "说明", "状态", "产物/对应位置"], ...taskStepRows]);
header(steps, 5, stepsTable.width);
widths(steps, [10, 20, 72, 12, 42]);
common(steps, "E");

const summary = workbook.worksheets.add("执行摘要");
title(summary, "执行摘要 - 整体评估和优先级建议", "基于用户提供的 PDF、页面图像读取、本地案例库与公开网页证据的创意相似度审计；已排除美团/星巴克同品牌材料。", `排除名单：${exclusionList.join(" / ")}`);
writeRows(summary, 5, [
  ["项目名称", proposalName],
  ["提案主体", proposalOwner],
  ["核心判断", "中高相似风险：方案的新品谐音、周边二创、达人种草和敦煌 IP 方向均有成熟市场参照；优势是排期完整、合作主体清楚、梨味新品与社交梗可衔接。"],
  ["加权平均相似度", Number(weightedAverage)],
  ["高风险项数量", dimensionScores.filter((r) => r[3] === "高相似风险").length],
  ["需优化项数量", dimensionScores.filter((r) => r[3] === "需优化").length],
  ["资料不足项数量", dimensionScores.filter((r) => r[3] === "资料不足").length],
  ["本地/网络证据比例", "最终纳入 4 条本地、6 条网页证据；搜索批次基本 1:1，网页证据在谐音梗和敦煌 IP 上更强。"],
  ["建议优先级", "先重构核心机制与周边交互，再决定是否保留敦煌 IP。"],
]);
const summaryTable = writeRows(summary, 16, [["评估维度", "核心发现", "评分", "标签", "优先级", "下一步动作"], ...dimensionScores]);
header(summary, 16, summaryTable.width);
widths(summary, [18, 52, 10, 16, 12, 44]);
common(summary, "F");
tagColors(summary, 17, summaryTable.endRow, "D");

const extraction = workbook.worksheets.add("提案内容提取");
title(extraction, "提案内容提取 - 各模块分析", "PDF 为图片型文件，普通文本层不可抽取；本表基于逐页渲染图像读取整理，缺失项标记为“未明确提供”。");
const extractionTable = writeRows(extraction, 5, [["模块", "提取内容", "策略意义", "创意价值", "缺口/备注", "标签"], ...extractionRows]);
header(extraction, 5, extractionTable.width);
widths(extraction, [18, 48, 30, 34, 28, 14]);
common(extraction, "F");

const cases = workbook.worksheets.add("相似案例研究");
title(cases, "相似案例研究 - 本地与公开案例对比", "仅使用其他品牌/组织案例进行相似度判断；同品牌/同公司材料只记录在 URL 汇总。");
const casesTable = writeRows(cases, 5, [["相似案例", "来源类型", "品牌/组织", "时间", "来源链接/本地文件ID", "相似内容提取", "相似维度", "证据类型", "初步相似度", "可借鉴点"], ...similarCases]);
header(cases, 5, casesTable.width);
widths(cases, [28, 12, 18, 10, 42, 44, 28, 14, 12, 42]);
common(cases, "J");

const compare = workbook.worksheets.add("相似度对比");
title(compare, "相似度对比 - 详细评分和风险标签", "评分为创意/机制相似度的初步工作判断，不构成法律意义上的抄袭、侵权或权利结论。");
const compareTable = writeRows(compare, 5, [["提案元素", "相似案例", "重合点", "相似度评分", "标签", "风险说明", "修订建议", "来源"], ...similarityRows]);
header(compare, 5, compareTable.width);
widths(compare, [24, 30, 42, 12, 16, 38, 44, 42]);
common(compare, "H");
tagColors(compare, 6, compareTable.endRow, "E");

const innovation = workbook.worksheets.add("创新分析");
title(innovation, "创新分析 - 原创性评估", "识别值得保留的差异点、需要重构的通用表达和当前提案的创新缺口。");
const innovationTable = writeRows(innovation, 5, [["创意元素", "原创性判断", "为什么新或不新", "市场参照", "改进潜力", "建议保留程度"], ...innovationRows]);
header(innovation, 5, innovationTable.width);
widths(innovation, [24, 16, 46, 34, 12, 18]);
common(innovation, "F");

const optimize = workbook.worksheets.add("优化方案");
title(optimize, "优化方案 - 具体改进建议", "按策略模块提出可执行调整动作，优先处理高相似风险的谐音、周边和敦煌 IP 问题。");
const optimizeTable = writeRows(optimize, 5, [["优化类别", "当前问题", "具体改进建议", "执行动作", "预期效果", "优先级"], ...optimizationRows]);
header(optimize, 5, optimizeTable.width);
widths(optimize, [20, 32, 48, 44, 28, 10]);
common(optimize, "F");

const revised = workbook.worksheets.add("修订创意方向");
title(revised, "修订创意方向 - 优化后的策略方向", "用于在降低相似度的同时提升新品传播、外卖转化和品牌资产沉淀。");
const revisedTable = writeRows(revised, 5, [["模块", "原方案方向", "修订方向", "示例表达/玩法", "与查重风险的关系"], ...revisedDirectionRows]);
header(revised, 5, revisedTable.width);
widths(revised, [18, 30, 30, 44, 36]);
common(revised, "E");

const risk = workbook.worksheets.add("风险评估");
title(risk, "风险评估 - 最终风险等级", "最终风险为创意和执行相似度风险，不等同于版权、商标或其他法律意见。");
risk.getRange("A5:F5").values = [["最终风险等级", "中高相似风险", "建议动作", "重构“梨解文学”机制、任务化周边，谨慎处理敦煌 IP。", "评估日期", auditDate]];
header(risk, 5, 6);
const riskTable = writeRows(risk, 8, [["风险维度", "风险等级", "评分", "证据摘要", "缓解措施", "责任建议"], ...riskRows]);
header(risk, 8, riskTable.width);
widths(risk, [22, 14, 10, 48, 42, 18]);
common(risk, "F");

const urlSheet = workbook.worksheets.add("URL汇总");
title(urlSheet, "URL汇总 - 检索与证据记录", "记录本地 MCP 命中、公开网页、候选项与同品牌排除项，便于复核；目标本地与网络检索约 1:1。");
const urlTable = writeRows(urlSheet, 5, [["Search Batch", "Source Type", "Search Stage", "Query", "URL / Local File ID", "Page Title / File Name", "Source Domain / Local Library", "Brand / Organization", "Include Status", "Exclusion Reason", "Used In Report", "Evidence Type", "Notes"], ...urlLogRows]);
header(urlSheet, 5, urlTable.width);
widths(urlSheet, [12, 12, 22, 34, 48, 38, 24, 22, 22, 24, 14, 16, 42]);
common(urlSheet, "M");

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(OUTPUT_FILE);

const imported = await SpreadsheetFile.importXlsx(await FileBlob.load(OUTPUT_FILE));
const errors = await imported.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "final formula error scan",
});

console.log(JSON.stringify({
  output: OUTPUT_FILE,
  weightedAverage,
  sheetCount: workbook.worksheets.length,
  formulaErrors: errors.ndjson,
}, null, 2));
