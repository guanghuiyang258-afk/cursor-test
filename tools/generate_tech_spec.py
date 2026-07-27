"""生成《鞋类垂直电商平台技术方案》Word 文档。

用法：python3 tools/generate_tech_spec.py [输出路径]
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from docx_builder import SpecDocument

DOCS = Path(__file__).resolve().parent.parent / "docs"
OUTPUT = DOCS / "鞋类电商平台技术方案.docx"
ARCH_IMAGE = DOCS / "images" / "architecture.png"


def ensure_architecture_image():
    """架构图已随仓库提交，缺失时才调用绘图脚本重新生成（该脚本依赖 matplotlib）。"""
    if ARCH_IMAGE.exists():
        return ARCH_IMAGE
    from draw_architecture import build

    return build(ARCH_IMAGE.parent)


def build_cover(d: SpecDocument):
    d.cover(
        "鞋类垂直电商平台技术方案",
        "Sneaker E-Commerce Platform · Technical Design Document",
        [
            ["文档名称", "鞋类垂直电商平台技术方案"],
            ["文档版本", "V1.0"],
            ["文档状态", "评审稿"],
            ["业务定位", "以运动鞋 / 潮流球鞋为核心品类的自营 + 商家入驻混合电商平台"],
            ["覆盖范围", "总体架构、用户体系、商品与库存、购物车、订单交易、支付、高并发与性能、可观测性、安全风控、实施路径"],
            ["读者对象", "架构师、后端 / 前端 / 客户端研发、测试、运维（SRE）、产品与项目管理"],
            ["前置约定", "技术栈以 Java 生态为主（Spring Cloud Alibaba），文中方案对 Go / Node.js 生态同样适用，仅组件选型需替换"],
        ],
    )
    d.toc()


def chapter_1(d: SpecDocument):
    d.h1("1  概述")

    d.h2("1.1 项目背景")
    d.p(
        "鞋类是电商中标准化程度高、但履约与售后复杂度同样高的品类。一双鞋对应固定的款式与配色，"
        "却要按尺码拆分成十余个可售单元；消费者高度关注正品保障与尺码是否合脚；"
        "限量款发售时会在极短时间内形成远超日常量级的瞬时流量。"
        "本方案面向从零搭建的鞋类垂直电商平台，给出可落地的系统架构、核心链路设计与高并发应对策略。"
    )

    d.h2("1.2 方案目标")
    d.bullets([
        "**业务完整性**：覆盖用户、商品、库存、购物车、订单、支付、履约、售后、营销的完整闭环，支持自营与商家入驻两种经营模式。",
        "**高并发承载**：日常稳定支撑万级 QPS，大促支撑 4 万级 QPS，限量发售场景支撑瞬时 5 万级 QPS 读与 1 万级 TPS 写，且不出现超卖。",
        "**资金与数据安全**：支付链路可对账、可追溯、可回滚，敏感数据加密存储，满足个人信息保护与支付合规要求。",
        "**演进能力**：初期以模块化单体或少量服务快速上线，随着业务增长可平滑拆分为微服务，避免推倒重来。",
        "**可观测与可运维**：核心链路具备指标、日志、链路追踪三位一体的观测能力，具备完整的降级预案。",
    ])

    d.h2("1.3 鞋类品类的特殊性与技术挑战")
    d.p("相比通用电商，鞋类业务有几个必须在架构层面提前考虑的差异点，它们直接决定了商品模型、库存模型和高并发方案的设计。")
    d.table(
        ["业务特性", "对系统的具体影响", "本方案的应对"],
        [
            ["一款多码，SKU 数量膨胀", "单个 SPU 常见 12~20 个尺码 × 3~8 个配色，SKU 量是服装类的数倍，库存记录与缓存条目随之放大",
             "SPU / SKU 两级模型 + 尺码矩阵聚合查询，详情页一次性下发全尺码库存位图，避免逐码请求"],
            ["尺码体系不统一", "US / UK / EU / CM 多套标准并存，且不同品牌、不同鞋楦存在偏码", "独立的码表服务与品牌偏码系数，提供换码换算与个性化尺码推荐"],
            ["因尺码不合导致的退换率高", "换码（退回原码、补发新码）是高频操作，且必须锁定新尺码库存", "售后流程中单独设计“换码”单据类型，换码时预占目标 SKU 库存"],
            ["正品诉求强烈", "假货投诉对平台声誉是致命打击", "商家资质与货源审核、一物一码溯源、第三方鉴定环节可插入履约流程"],
            ["限量款发售（抢购 / 抽签）", "开售瞬间流量呈脉冲式，是全站最高峰，且黄牛集中攻击", "独立的发售服务与资源池，静态化 + 排队令牌 + Redis 原子扣减 + 风控前置，详见第 9 章"],
            ["高客单价、强促销依赖", "满减、券、分期、以旧换新等叠加计算复杂", "统一计价引擎，购物车试算与下单结算共用同一套规则，保证价格一致"],
        ],
        widths=[3.6, 5.6, 5.8],
        caption="鞋类业务特性与技术应对",
    )

    d.h2("1.4 术语约定")
    d.table(
        ["术语", "含义"],
        [
            ["SPU", "Standard Product Unit，标准商品单元。一款鞋的一个配色，例如“某品牌跑鞋 黑白配色”"],
            ["SKU", "Stock Keeping Unit，最小库存单元。SPU + 具体尺码，例如“某品牌跑鞋 黑白 US 9.5”"],
            ["可售库存", "允许被下单占用的数量，等于实物库存减去已占用与安全库存"],
            ["预占（占用）", "下单未支付阶段临时锁定库存，支付成功后转为真实扣减，超时未支付则释放"],
            ["幂等", "同一请求重复提交多次，系统状态与副作用只发生一次"],
            ["SLO", "Service Level Objective，服务质量目标，如 P99 延迟、可用性"],
            ["抽签发售（Raffle）", "限量商品不按先到先得，而是在报名窗口结束后按规则随机抽取中签用户"],
        ],
        widths=[3.2, 11.8],
        caption="术语表",
    )


def chapter_2(d: SpecDocument):
    d.h1("2  业务范围与核心流程")

    d.h2("2.1 参与角色")
    d.table(
        ["角色", "主要诉求", "涉及系统"],
        [
            ["消费者（C 端）", "找到想要的鞋、确认尺码、放心下单、快速收货、方便退换", "App / 小程序 / H5、商品、购物车、交易、支付、售后"],
            ["入驻商家（B 端）", "上架管理、库存同步、订单处理、发货、结算", "商家后台、商品、库存、订单、结算"],
            ["平台运营", "商品审核、营销活动、发售配置、价格与库存管控、客诉处理", "运营后台、营销、发售、风控、客服工作台"],
            ["仓储 / 物流", "拣货、打包、发货、退货入库", "WMS 对接、履约、物流轨迹"],
            ["财务", "对账、结算、退款审核、发票", "支付、对账、结算、发票"],
        ],
        widths=[2.8, 6.0, 6.2],
        caption="系统参与角色",
    )

    d.h2("2.2 消费者主链路")
    d.p("从流量进入到交易完成，主链路可拆解为八个环节，本方案后续章节按环节逐一展开设计。")
    d.numbered([
        "**发现**：首页推荐 / 分类导航 / 搜索 / 榜单 / 发售日历，承接绝大部分读流量。",
        "**决策**：商品详情页展示配色、尺码矩阵、实时库存、尺码推荐、评价与鉴定信息。",
        "**加购**：加入购物车或直接购买；购物车需支持游客态并在登录后合并。",
        "**结算**：选择收货地址、优惠券、支付方式，调用计价引擎试算，生成订单并预占库存。",
        "**支付**：创建支付单、唤起渠道、等待异步回调，并以主动查询作为兜底。",
        "**履约**：订单拆单、路由至仓库或商家、拣货发货、物流轨迹回传。",
        "**售后**：退款、退货、换码三类单据，换码需同时处理退回与新发。",
        "**复购**：会员积分、尺码档案沉淀、个性化推荐与召回。",
    ])

    d.h2("2.3 功能模块清单")
    d.table(
        ["域", "模块", "关键能力", "优先级"],
        [
            ["用户域", "账号、认证、会员、地址、尺码档案", "多端登录、第三方授权、会员等级与积分、鞋码偏好", "P0"],
            ["商品域", "类目、品牌、SPU / SKU、码表、搜索、推荐", "多维筛选、尺码换算、偏码提示、个性化排序", "P0"],
            ["库存域", "库存中心、多仓、预占、对账", "原子扣减、防超卖、可用量实时下发", "P0"],
            ["交易域", "购物车、计价、订单、履约、售后", "游客购物车、优惠叠加、状态机、换码单", "P0"],
            ["支付域", "支付网关、退款、对账、结算", "多渠道路由、回调幂等、日切对账、商家结算", "P0"],
            ["营销域", "优惠券、满减、秒杀、拼团、发售抽签", "活动配置、库存隔离、防刷", "P1"],
            ["内容域", "评价、晒单、社区、鉴定报告", "图文视频、审核、UGC 风控", "P2"],
            ["支撑域", "网关、配置中心、消息、任务调度、风控、可观测", "限流熔断、灰度、全链路追踪", "P0"],
        ],
        widths=[2.0, 3.6, 7.0, 1.6],
        caption="功能模块与优先级",
        align_center_cols=(3,),
    )
    d.note("P0 为首个可上线版本必备，P1 为紧随其后的增长能力，P2 可在主链路稳定后迭代。")


def chapter_3(d: SpecDocument):
    d.h1("3  总体架构")

    d.h2("3.1 架构原则")
    d.bullets([
        "**读写分离、冷热分离**：商品浏览等读多写少的场景走缓存与静态化；交易写路径保持短、可控、可幂等。",
        "**核心链路最短**：下单支付链路只依赖必要服务，非核心依赖（推荐、积分、消息推送）全部异步化，避免被弱依赖拖垮。",
        "**服务无状态**：应用层不保存会话与业务状态，状态下沉到 Redis 与数据库，从而可以任意水平扩容。",
        "**能力分层复用**：库存、计价、支付、风控作为中台能力对外提供统一接口，营销活动与发售场景复用而不重写。",
        "**演进优先于完美**：初期按域划分模块化单体，接口与数据表按未来拆分的边界设计，规模增长后按域独立部署。",
        "**一切可降级**：每个非核心功能都有开关与兜底策略，极端流量下保证“能浏览、能下单、能支付”。",
    ])

    d.h2("3.2 技术架构图")
    d.p(
        "系统自上而下分为七层，层与层之间通过明确的接口通信，只允许自上而下依赖，禁止跨层直接访问数据库。"
        "右侧的支撑体系（服务治理、可观测性、安全合规、研发交付、质量保障）横向贯穿所有层次，"
        "不属于某一层，而是所有层共同使用的基础能力。"
    )
    d.landscape_figure(ensure_architecture_image(), width_cm=25.1,
                       caption="平台整体技术架构")
    d.p(
        "看这张图时有三个要点。第一，业务服务层的每个服务独占自己的数据表，服务之间只通过接口或消息通信；"
        "第二，中台能力层的存在是为了让库存扣减、计价、支付、风控这些高风险逻辑只有一份实现，"
        "营销活动与限量发售复用而不重写，避免出现多套库存扣减代码这类事故源头；"
        "第三，限量发售服务虽然画在业务服务层，但它在物理上独立部署、使用独立的数据库与 Redis 分片，"
        "目的是让发售时的脉冲流量即使把自己打满也不会影响常规交易。"
    )

    d.h2("3.3 各层职责")
    d.p("下表逐层说明职责边界与关键组件，可与上图对照阅读。")
    d.table(
        ["层次", "职责", "关键组件"],
        [
            ["客户端层", "面向消费者的多端应用，以及面向商家、运营、客服的管理端", "原生 App + 跨端框架、小程序、静态资源走 CDN"],
            ["接入层", "域名解析、四七层负载、DDoS 清洗、WAF、静态与动态加速", "DNS、LVS / SLB、Nginx / OpenResty、CDN、WAF"],
            ["网关层", "统一鉴权、路由、限流熔断、协议转换、灰度分流、签名校验、日志埋点", "Apache APISIX 或 Spring Cloud Gateway、Sentinel"],
            ["业务服务层", "按域拆分的业务微服务，承载领域逻辑与流程编排", "用户、商品、搜索、购物车、订单、支付、库存、营销、发售、履约、售后等服务"],
            ["中台能力层", "跨业务复用的通用能力，高风险逻辑只保留一份实现", "计价引擎、支付网关、风控引擎、库存扣减内核、消息中心、任务调度、码表服务"],
            ["数据存储层", "关系存储、缓存、消息、检索、分析与文件存储", "MySQL 分库分表、Redis Cluster、RocketMQ、Elasticsearch、ClickHouse、对象存储"],
            ["基础设施层", "容器编排、多可用区部署、弹性伸缩与制品管理", "Kubernetes、多可用区、HPA、镜像仓库与制品库"],
            ["支撑体系（横向）", "贯穿所有层的治理、观测、安全、交付与质量能力", "Nacos、Sentinel、Prometheus、SkyWalking、ELK、KMS、CI / CD、压测与混沌工程"],
        ],
        widths=[2.6, 6.2, 6.2],
        caption="分层架构与职责",
    )

    d.h2("3.4 服务拆分")
    d.p("每个服务独占自己的数据库表，跨服务数据一律通过接口或消息获取，禁止跨库联表查询，为后续独立扩容与独立发布留出空间。")
    d.table(
        ["服务", "核心职责", "主要存储", "读写特征"],
        [
            ["user-service", "注册登录、账号资料、会员积分、地址、尺码档案", "MySQL + Redis", "读多写少，登录态高频"],
            ["product-service", "类目品牌、SPU / SKU、码表、详情聚合", "MySQL + Redis + 本地缓存", "极端读多写少"],
            ["search-service", "搜索、筛选、排序、推荐召回", "Elasticsearch + 向量索引", "纯读，高并发"],
            ["inventory-service", "可售库存、预占释放、多仓分配、库存对账", "MySQL + Redis（Lua 原子扣减）", "高并发读 + 强一致写"],
            ["cart-service", "购物车增删改查、游客合并、失效校验、价格试算", "Redis 主存 + MySQL 落库", "读写均衡，写频繁"],
            ["order-service", "下单、订单查询、状态机、超时取消、拆单", "MySQL 分库分表", "写重，事务要求高"],
            ["payment-service", "支付单、渠道路由、回调处理、退款、对账", "MySQL（独立实例）", "写重，资金强一致"],
            ["fulfillment-service", "履约单、仓库路由、发货、物流轨迹", "MySQL", "写中等"],
            ["aftersale-service", "退款 / 退货 / 换码单据与流程", "MySQL", "写中等"],
            ["promotion-service", "优惠券、满减、活动规则、核销", "MySQL + Redis", "读多写少，活动期突增"],
            ["release-service", "限量发售、抢购、抽签、资格校验", "Redis 为主 + MySQL 存档", "极端脉冲流量"],
            ["risk-service", "设备指纹、行为评分、黄牛识别、名单管理", "Redis + ClickHouse", "高频实时判定"],
        ],
        widths=[3.0, 5.4, 3.4, 3.2],
        caption="服务清单与存储归属",
    )

    d.h2("3.5 技术选型")
    d.table(
        ["类别", "选型", "理由", "备选"],
        [
            ["开发语言", "Java 17 + Spring Boot 3", "电商领域生态成熟、中间件客户端完善、团队招聘面广", "Go（高并发网关与发售服务可局部采用）"],
            ["微服务框架", "Spring Cloud Alibaba", "Nacos / Sentinel / Seata 组合与国内云环境适配度高", "Dubbo 3"],
            ["注册与配置中心", "Nacos", "服务发现与动态配置一体，支持配置灰度推送", "Consul、Apollo"],
            ["网关", "Apache APISIX", "基于 OpenResty，性能高，插件生态丰富，支持热更新路由", "Spring Cloud Gateway"],
            ["关系数据库", "MySQL 8.0（InnoDB）", "事务能力与运维经验成熟，配合分库分表可支撑大规模交易", "PolarDB、TiDB（超大规模时）"],
            ["分库分表", "ShardingSphere-JDBC", "客户端模式无额外网络跳数，支持影子库压测", "Vitess、自研路由层"],
            ["缓存", "Redis 7 Cluster + Caffeine 本地缓存", "多级缓存抵挡热点，Lua 脚本保证库存扣减原子性", "KeyDB、Tair"],
            ["消息队列", "RocketMQ 5", "原生支持事务消息与定时 / 延时消息，契合订单超时与最终一致场景", "Kafka（用于日志与数仓管道）"],
            ["检索引擎", "Elasticsearch 8", "多维筛选与聚合能力强，支持向量检索做相似款推荐", "OpenSearch"],
            ["分布式事务", "RocketMQ 事务消息 + 本地消息表；库存采用预占 / 确认 / 释放", "避免强一致锁带来的吞吐损失，以最终一致换取高可用", "Seata AT / TCC"],
            ["定时任务", "XXL-JOB", "分片广播与失败重试完善，便于对账与超时扫描", "ElasticJob"],
            ["对象存储与 CDN", "对象存储 + 商用 CDN", "商品图与视频占带宽主体，必须边缘加速", "自建 Nginx 缓存"],
            ["容器与编排", "Docker + Kubernetes", "弹性伸缩与滚动发布标准化", "云托管容器服务"],
            ["可观测", "Prometheus + Grafana + Loki / ELK + SkyWalking", "指标、日志、链路三支柱齐备", "云厂商 APM"],
        ],
        widths=[2.4, 3.8, 6.2, 2.6],
        caption="技术选型与理由",
    )

    d.h2("3.6 部署拓扑")
    d.p(
        "生产环境采用同城双可用区部署，应用无状态实例在两个可用区对等部署，通过负载均衡按权重分发；"
        "MySQL 采用一主两从跨可用区，主库故障时由高可用组件自动切换；Redis Cluster 每个分片主从跨可用区；"
        "消息队列 Broker 多副本部署。跨地域灾备以数据异步复制加冷备集群的形式实现。"
    )
    d.code(
        """
                        ┌──────────── 用户（App / 小程序 / H5 / PC）────────────┐
                                        │  静态资源 → CDN 边缘节点
                                        ▼
                              DNS → DDoS 清洗 → WAF → SLB
                                        │
                              ┌─────────┴─────────┐
                              ▼                   ▼
                        APISIX 网关 (AZ-A)   APISIX 网关 (AZ-B)     ← 统一鉴权 / 限流 / 灰度
                              │                   │
                    ┌─────────┴───────────────────┴─────────┐
                    ▼                                       ▼
        ┌───────────────────────────┐           ┌───────────────────────────┐
        │  业务服务 Pod 组 (AZ-A)   │  ◄─────►  │  业务服务 Pod 组 (AZ-B)   │
        │  user / product / cart    │  Nacos    │  order / payment / release│
        └───────────┬───────────────┘           └───────────┬───────────────┘
                    │                                       │
        ┌───────────┴───────────────────────────────────────┴───────────┐
        │  中台能力：库存中心 · 计价引擎 · 支付网关 · 风控引擎           │
        └───────────┬───────────────────────────────────────┬───────────┘
                    ▼                                       ▼
        Redis Cluster (主从跨 AZ)                MySQL 主 + 从×2 (跨 AZ)
        RocketMQ (多副本)                        Elasticsearch (多分片多副本)
                    │
                    ▼
        数据管道 → 数仓 / ClickHouse → BI 报表 · 实时风控 · 推荐特征
        """,
        caption="生产环境部署拓扑",
    )


def chapter_4(d: SpecDocument):
    d.h1("4  用户与账号体系")

    d.h2("4.1 账号模型")
    d.p(
        "采用“统一用户主体 + 多身份绑定”的模型。用户主体（user）只保存全局唯一标识与基础属性，"
        "手机号、邮箱、微信、Apple ID 等作为身份凭证（user_identity）挂在主体下。"
        "这样同一个人用不同方式登录都会归到同一账号，避免出现重复账号导致订单与积分割裂。"
    )
    d.bullets([
        "**user_id** 采用雪花算法生成的 64 位整型，全局唯一、趋势递增，便于作为分片键。",
        "**手机号**为主要账号锚点，注册时必须完成短信验证，第三方登录若未绑定手机号则引导绑定。",
        "**注销**采用软删除 + 标记，保留交易与资金相关记录以满足审计要求，个人身份字段做匿名化处理。",
    ])

    d.h2("4.2 登录注册方式")
    d.table(
        ["方式", "流程要点", "安全控制"],
        [
            ["手机号 + 短信验证码", "发码接口限流，验证码 5 分钟有效、一次性消费，未注册则自动注册", "同手机号 60 秒一次、单日上限，滑块验证前置，IP 与设备维度限流"],
            ["手机号 / 邮箱 + 密码", "密码使用 Argon2id 加盐哈希存储，绝不明文或可逆加密", "连续失败 5 次锁定 15 分钟并要求验证码，弱密码校验"],
            ["第三方 OAuth（微信 / Apple / QQ）", "标准授权码模式，回传 code 换取 openid / unionid 并绑定身份", "state 参数防 CSRF，回调域名白名单"],
            ["微信小程序静默登录", "wx.login 获取 code，服务端换取 session_key 与 openid", "session_key 不下发客户端，服务端加密存储"],
            ["一键登录（运营商）", "运营商取号能力，体验最好，用于提升转化", "取号 token 一次性使用，与设备指纹绑定"],
        ],
        widths=[3.2, 5.8, 6.0],
        caption="登录注册方式与安全控制",
    )

    d.h2("4.3 认证与会话")
    d.p(
        "服务端不保存会话状态，采用双令牌机制：Access Token 为短时效 JWT，Refresh Token 为长时效随机串并存储在 Redis。"
        "网关统一校验 Access Token 签名与有效期，校验通过后把 user_id 注入内部请求头，业务服务不再重复解析令牌。"
    )
    d.table(
        ["要素", "设计", "说明"],
        [
            ["Access Token", "JWT（RS256），有效期 2 小时", "载荷仅含 user_id、设备类型、签发时间，不放敏感信息"],
            ["Refresh Token", "128 位随机串，有效期 30 天，存 Redis 并与设备绑定", "刷新时轮换（rotate），旧令牌立即失效，可检测令牌盗用"],
            ["签名密钥", "非对称密钥，私钥存 KMS，网关只持有公钥", "支持密钥轮换，JWKS 端点下发多个有效公钥"],
            ["主动失效", "Redis 维护令牌黑名单与用户级版本号", "改密、注销、风控封禁时提升版本号，使历史令牌全部作废"],
            ["多端策略", "同类型设备互踢，不同类型（App / 小程序 / PC）可并存", "按 user_id + device_type 维度存储活跃令牌"],
        ],
        widths=[2.6, 5.6, 6.8],
        caption="令牌与会话设计",
    )

    d.h2("4.4 授权模型")
    d.p(
        "C 端用户只需要判断“资源是否属于自己”，因此在服务层统一做归属校验（订单、地址、购物车必须校验 user_id 一致），"
        "这是防止越权访问最关键的一道防线。B 端商家后台与运营后台采用 RBAC：用户 - 角色 - 权限点三级模型，"
        "权限点粒度到接口与数据范围（例如商家只能看到自己店铺的订单）。"
    )

    d.h2("4.5 鞋码档案与尺码推荐")
    d.p(
        "鞋类退换货中占比最高的原因是尺码不合，因此把用户的尺码数据作为一等公民建模，既能提升转化又能降低退换成本。"
    )
    d.bullets([
        "**尺码档案**：记录用户常穿尺码（按品牌区分）、脚长（厘米）、脚宽偏好、是否习惯穿厚袜，可由用户填写或从历史订单推断。",
        "**换算能力**：以脚长厘米为中间基准，结合品牌码表完成 US / UK / EU 之间的换算。",
        "**偏码系数**：运营为每个鞋款维护偏码标记（偏小 / 正常 / 偏大）与建议值，详情页据此提示“建议比平时大半码”。",
        "**推荐模型**：以“用户历史成交尺码 + 该鞋款退换率分布 + 同脚长人群的选择分布”作为特征，输出推荐尺码与置信度；冷启动用户回退到品牌码表换算。",
        "**反馈闭环**：售后单中的换码原因（偏大 / 偏小）回流为该鞋款的偏码修正信号，形成自动校准。",
    ])

    d.h2("4.6 会员与积分")
    d.p(
        "会员等级按滚动周期内的实付金额与消费频次计算，等级对应包邮次数、专属折扣、发售抽签加权等权益；"
        "积分采用“账户 + 流水”双表结构，所有变动必须写流水且带业务单号做幂等，禁止直接改余额。"
        "积分发放在订单完成且过了售后期后再入账，避免退款导致积分透支。"
    )

    d.h2("4.7 账号安全")
    d.table(
        ["风险", "防护措施"],
        [
            ["撞库与暴力破解", "登录失败次数分级挑战（验证码 → 锁定），异地异设备登录二次验证，弱密码与泄露密码库比对"],
            ["短信轰炸与验证码盗刷", "多维度限流（手机号 / IP / 设备 / 全局），滑块或行为验证前置，短信通道成本告警"],
            ["越权访问他人数据", "服务层强制归属校验，对外 ID 使用不可枚举的混淆值，敏感接口二次鉴权"],
            ["个人信息泄露", "手机号、身份证、地址加密存储（AES-256，密钥在 KMS）；查询接口默认脱敏；导出与批量查询走审批并留痕"],
            ["内部人员风险", "后台操作全量审计日志，敏感操作双人复核，生产数据访问经跳板机并录屏"],
            ["合规要求", "遵循个人信息保护法的最小必要与告知同意原则，提供数据导出与账号注销通道；出海业务额外满足 GDPR"],
        ],
        widths=[3.6, 11.4],
        caption="账号安全风险与防护",
    )

    d.h2("4.8 核心表结构")
    d.code(
        """
CREATE TABLE `user` (
  `user_id`       BIGINT       NOT NULL COMMENT '雪花 ID',
  `nickname`      VARCHAR(64)  NOT NULL DEFAULT '',
  `avatar_url`    VARCHAR(256) NOT NULL DEFAULT '',
  `gender`        TINYINT      NOT NULL DEFAULT 0 COMMENT '0未知 1男 2女',
  `mobile_cipher` VARBINARY(128) DEFAULT NULL COMMENT '手机号密文',
  `mobile_hash`   CHAR(64)     DEFAULT NULL COMMENT '手机号 HMAC，用于精确查询',
  `password_hash` VARCHAR(128) DEFAULT NULL COMMENT 'Argon2id',
  `member_level`  TINYINT      NOT NULL DEFAULT 0,
  `status`        TINYINT      NOT NULL DEFAULT 1 COMMENT '1正常 2冻结 3注销',
  `token_version` INT          NOT NULL DEFAULT 0 COMMENT '提升即令历史令牌失效',
  `created_at`    DATETIME(3)  NOT NULL DEFAULT CURRENT_TIMESTAMP(3),
  `updated_at`    DATETIME(3)  NOT NULL DEFAULT CURRENT_TIMESTAMP(3)
                               ON UPDATE CURRENT_TIMESTAMP(3),
  PRIMARY KEY (`user_id`),
  UNIQUE KEY `uk_mobile_hash` (`mobile_hash`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE `user_identity` (
  `id`            BIGINT       NOT NULL AUTO_INCREMENT,
  `user_id`       BIGINT       NOT NULL,
  `identity_type` TINYINT      NOT NULL COMMENT '1手机 2邮箱 3微信 4Apple 5QQ',
  `identity_key`  VARCHAR(128) NOT NULL COMMENT 'openid / unionid / 邮箱等',
  `union_key`     VARCHAR(128) DEFAULT NULL,
  `created_at`    DATETIME(3)  NOT NULL DEFAULT CURRENT_TIMESTAMP(3),
  PRIMARY KEY (`id`),
  UNIQUE KEY `uk_type_key` (`identity_type`, `identity_key`),
  KEY `idx_user` (`user_id`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE `user_shoe_profile` (
  `user_id`        BIGINT      NOT NULL,
  `foot_length_mm` SMALLINT    DEFAULT NULL COMMENT '脚长毫米',
  `width_pref`     TINYINT     NOT NULL DEFAULT 0 COMMENT '0未知 1窄 2标准 3宽',
  `usual_size_json` JSON       DEFAULT NULL COMMENT '{"brandId":"US 9.5"} 按品牌记录常穿码',
  `thick_sock`     TINYINT     NOT NULL DEFAULT 0,
  `updated_at`     DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3)
                              ON UPDATE CURRENT_TIMESTAMP(3),
  PRIMARY KEY (`user_id`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
        """,
        caption="用户域核心表",
    )


def chapter_5(d: SpecDocument):
    d.h1("5  商品与库存")

    d.h2("5.1 商品模型")
    d.p(
        "商品采用四层结构：款式（style，同一鞋型的所有配色）→ SPU（具体配色）→ SKU（配色 + 尺码）→ 库存单元（SKU + 仓库）。"
        "款式层的存在让“同款其他配色”的展示与推荐变得自然，也便于按鞋型维度做销量统计与尺码分析。"
    )
    d.table(
        ["层级", "对应实体", "示例", "关键字段"],
        [
            ["款式 style", "一个鞋型", "某品牌经典跑鞋", "鞋型 ID、品牌、系列、鞋楦类型、发售年份"],
            ["SPU", "鞋型的一个配色", "该跑鞋 黑白配色", "SPU ID、标题、主图、配色名、货号（Style Code）、售价区间"],
            ["SKU", "配色的一个尺码", "该跑鞋 黑白 US 9.5", "SKU ID、尺码标准与值、条码、售价、重量体积"],
            ["库存单元", "SKU 在某仓的库存", "该 SKU 在华东仓 37 件", "仓库 ID、实物量、可售量、占用量、在途量"],
        ],
        widths=[2.4, 3.0, 3.8, 5.8],
        caption="商品四层模型",
    )
    d.note("货号（Style Code）是鞋类的行业通用标识，务必作为可搜索字段，资深买家常直接用货号搜索。")

    d.h2("5.2 尺码体系与码表")
    d.p(
        "尺码是鞋类商品模型的核心复杂度来源。设计上把“尺码标准”与“尺码值”分离，并以脚长（毫米）作为统一换算基准。"
        "每个品牌可以有独立码表，同品牌下不同鞋楦（宽楦 / 窄楦）可再挂偏码系数。"
    )
    d.bullets([
        "**size_chart** 表存储 品牌 + 性别 + 鞋型分类 下的码表，每行是一个尺码在 US / UK / EU / CM 各标准下的对应值。",
        "**展示策略**：详情页默认展示用户所在地区的主流标准（国内 EU 或 CM，北美 US），并提供切换与对照表。",
        "**偏码提示**：运营维护 fit_offset 字段（-1 偏小半码 / 0 正常 / +1 偏大半码），详情页与推荐算法共同消费。",
        "**尺码矩阵下发**：详情页一次性返回全部尺码的可售状态位图，避免用户切换尺码时逐次请求库存，这是详情页 QPS 优化的关键点。",
    ])

    d.h2("5.3 搜索与推荐")
    d.p(
        "搜索由 Elasticsearch 承载，索引以 SPU 为文档粒度，把可售尺码列表、价格区间、销量、评分等作为字段与排序因子，"
        "商品变更通过订阅数据库 binlog（Canal / Debezium）异步同步，保证近实时且不侵入业务写路径。"
    )
    d.table(
        ["能力", "实现要点"],
        [
            ["关键词检索", "中文分词 + 同义词词典（品牌别称、俗称、鞋型昵称）+ 拼音与首字母纠错；货号做精确匹配加权"],
            ["筛选维度", "品牌、类目、性别、尺码（关键：按可售尺码过滤）、价格区间、颜色、鞋面材质、适用场景、是否现货、是否包邮"],
            ["排序策略", "综合排序融合文本相关度、销量、转化率、库存健康度与个性化偏好；提供价格与上新时间等确定性排序"],
            ["个性化推荐", "召回层多路并行（协同过滤、向量相似款、品牌与尺码偏好、实时行为），排序层用轻量模型融合"],
            ["有尺码可售过滤", "把用户档案中的常穿码作为默认软过滤条件，避免推荐出没有他尺码的商品，显著提升点击转化"],
            ["搜索兜底", "ES 集群不可用时降级到缓存的热门词结果与类目页，保证不出现白屏"],
        ],
        widths=[3.0, 12.0],
        caption="搜索与推荐能力设计",
    )

    d.h2("5.4 库存模型")
    d.p("库存是电商最容易出问题的地方，核心原则是：可售量由库存中心唯一维护，任何业务方都不得直接更新库存表。")
    d.table(
        ["量值", "定义", "变化时机"],
        [
            ["实物量 physical", "仓库中实际存在的数量", "入库、出库、盘盈盘亏"],
            ["占用量 reserved", "已被未支付订单锁定的数量", "下单预占 +，支付成功或超时取消 −"],
            ["可售量 sellable", "可以继续售出的数量 = 实物量 − 占用量 − 安全库存 − 活动预留", "上述任一变化时重算"],
            ["在途量 in_transit", "调拨或采购在途，用于预售与补货提示", "调拨单、采购单状态流转"],
            ["活动预留 reserved_for_activity", "为限量发售或大促单独隔离的额度", "活动创建与结束"],
        ],
        widths=[3.4, 6.6, 5.0],
        caption="库存量值定义",
    )

    d.h2("5.5 库存扣减与防超卖")
    d.p(
        "库存扣减采用“Redis 原子预扣 + 数据库最终一致 + 定时对账补偿”的三段式方案：Redis 承担高并发下的准入判定，"
        "数据库保存权威账目，对账任务修正两者可能出现的偏差。"
    )
    d.numbered([
        "**预扣**：下单请求携带幂等 token 调用库存中心，库存中心执行 Lua 脚本，在单个 Redis 分片上原子地完成“判断可售量是否充足并扣减”，同时写入预占明细（防重复扣减）。",
        "**落库**：预扣成功后通过消息异步把占用明细写入数据库 inventory_reserve 表；下单事务与库存预扣通过本地消息表保证最终一致。",
        "**确认**：支付成功事件到达后，把占用转为真实出库（实物量减少、占用量减少），并生成库存流水。",
        "**释放**：订单超时未支付或用户取消时，反向执行 Lua 脚本归还可售量，并把预占明细置为已释放；释放操作以预占单号做幂等。",
        "**对账**：定时任务按 SKU 比对 Redis 可售量与数据库计算值，出现偏差时以数据库为准回写 Redis 并告警，防止偏差长期累积。",
    ])
    d.code(
        """
-- KEYS[1] = inv:sellable:{skuId}   （Hash Tag 保证同一 SKU 落在同一分片）
-- KEYS[2] = inv:reserve:{skuId}    （Hash：预占单号 -> 数量，用于幂等）
-- ARGV[1] = 预占单号(reserveNo)  ARGV[2] = 扣减数量  ARGV[3] = 预占明细 TTL(秒)
if redis.call('HEXISTS', KEYS[2], ARGV[1]) == 1 then
  return 2                              -- 重复请求，幂等返回成功
end
local sellable = tonumber(redis.call('GET', KEYS[1]))
if sellable == nil then
  return -1                             -- 缓存未预热，调用方回源数据库
end
local qty = tonumber(ARGV[2])
if sellable < qty then
  return 0                              -- 库存不足
end
redis.call('DECRBY', KEYS[1], qty)
redis.call('HSET', KEYS[2], ARGV[1], qty)
redis.call('EXPIRE', KEYS[2], tonumber(ARGV[3]))
return 1                                -- 预占成功
        """,
        caption="库存原子预扣 Lua 脚本",
    )
    d.p(
        "数据库层面额外设置最后一道防线：可售量字段加非负约束，更新语句写成 "
        "UPDATE inventory SET sellable = sellable - ? WHERE sku_id = ? AND sellable >= ?，"
        "依靠行锁与条件更新确保即使缓存层出现异常也绝不会出现负库存。"
    )

    d.h2("5.6 核心表结构")
    d.code(
        """
CREATE TABLE `sku` (
  `sku_id`      BIGINT       NOT NULL,
  `spu_id`      BIGINT       NOT NULL,
  `style_id`    BIGINT       NOT NULL COMMENT '鞋型 ID',
  `size_std`    TINYINT      NOT NULL COMMENT '1=US 2=UK 3=EU 4=CM',
  `size_value`  VARCHAR(16)  NOT NULL COMMENT '如 9.5 / 43 / 275',
  `foot_len_mm` SMALLINT     NOT NULL COMMENT '换算基准，便于跨标准比较',
  `barcode`     VARCHAR(64)  NOT NULL DEFAULT '',
  `price_cent`  BIGINT       NOT NULL COMMENT '售价（分），金额一律整型',
  `status`      TINYINT      NOT NULL DEFAULT 1 COMMENT '1上架 2下架',
  PRIMARY KEY (`sku_id`),
  KEY `idx_spu` (`spu_id`),
  UNIQUE KEY `uk_spu_size` (`spu_id`, `size_std`, `size_value`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE `inventory` (
  `sku_id`        BIGINT   NOT NULL,
  `warehouse_id`  INT      NOT NULL,
  `physical_qty`  INT      NOT NULL DEFAULT 0,
  `reserved_qty`  INT      NOT NULL DEFAULT 0,
  `sellable_qty`  INT      NOT NULL DEFAULT 0,
  `safety_qty`    INT      NOT NULL DEFAULT 0,
  `version`       BIGINT   NOT NULL DEFAULT 0 COMMENT '乐观锁',
  `updated_at`    DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3)
                              ON UPDATE CURRENT_TIMESTAMP(3),
  PRIMARY KEY (`sku_id`, `warehouse_id`),
  CONSTRAINT `ck_sellable_non_negative` CHECK (`sellable_qty` >= 0)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE `inventory_reserve` (
  `reserve_no`  VARCHAR(40) NOT NULL COMMENT '预占单号，幂等键',
  `order_no`    VARCHAR(40) NOT NULL,
  `sku_id`      BIGINT      NOT NULL,
  `qty`         INT         NOT NULL,
  `status`      TINYINT     NOT NULL COMMENT '1占用中 2已确认 3已释放',
  `expire_at`   DATETIME(3) NOT NULL,
  `created_at`  DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3),
  PRIMARY KEY (`reserve_no`),
  KEY `idx_order` (`order_no`),
  KEY `idx_status_expire` (`status`, `expire_at`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
        """,
        caption="商品与库存核心表",
    )


def chapter_6(d: SpecDocument):
    d.h1("6  购物车")

    d.h2("6.1 设计目标")
    d.bullets([
        "**低延迟**：加购与查询是高频操作，P99 延迟需控制在 150 毫秒以内。",
        "**支持游客**：未登录也能加购，登录后自动合并，减少转化流失。",
        "**价格与库存实时**：展示时必须回查最新价格与可售状态，避免用户按过期价格结算。",
        "**多端一致**：App、小程序、H5、PC 共用同一份服务端购物车。",
        "**与结算同源计价**：购物车试算与下单结算调用同一个计价引擎，杜绝“购物车显示优惠但下单不生效”的问题。",
    ])

    d.h2("6.2 存储方案")
    d.p(
        "购物车写操作频繁、数据量与用户数线性相关、且对一致性要求低于订单，因此以 Redis 作为主存储，MySQL 作为异步持久化备份。"
        "登录用户的数据不设过期时间（但设容量上限），游客数据设 30 天 TTL。"
    )
    d.table(
        ["维度", "方案", "理由"],
        [
            ["主存储", "Redis Cluster，Hash 结构", "单用户购物车整体读取只需一次 HGETALL，单条修改只影响一个 field"],
            ["持久化", "变更后发消息，消费端合并写入 MySQL（用户维度合并，秒级延迟）", "Redis 故障可恢复，同时为数仓提供购物车行为数据"],
            ["游客标识", "客户端生成 cart_token（UUID），存本地并随请求携带", "无需登录即可加购，服务端按 token 分桶"],
            ["容量上限", "单购物车最多 100 个 SKU，单 SKU 数量最多 10", "防止恶意刷量导致大 Key 与内存膨胀"],
            ["大 Key 防护", "监控单 Key 内存，超阈值告警并自动裁剪最旧条目", "避免单个大 Key 拖慢整个分片"],
        ],
        widths=[2.2, 6.4, 6.4],
        caption="购物车存储方案",
    )

    d.h2("6.3 数据结构")
    d.code(
        """
# 登录用户
Key   : cart:u:{userId}                    类型：Hash        过期：无（有容量上限）
Field : {skuId}
Value : {"skuId":10086,"spuId":2001,"qty":1,"selected":1,
         "priceSnapshotCent":89900,"sizeStd":1,"sizeValue":"9.5",
         "activityId":null,"addedAt":1727000000000,"source":"detail"}

# 游客
Key   : cart:g:{cartToken}                 类型：Hash        过期：30 天

# 辅助结构
Key   : cart:cnt:{userId}       类型：String   角标数量缓存，避免频繁全量读
Key   : cart:lock:{userId}      类型：String   合并购物车的分布式锁，防并发合并
        """,
        caption="Redis 购物车键设计",
    )
    d.note("Value 中的 priceSnapshotCent 只用于展示“降价提醒”，绝不用于结算；结算价格一律由计价引擎实时计算。")

    d.h2("6.4 关键流程")

    d.h3("6.4.1 加入购物车")
    d.numbered([
        "校验参数与登录态，未登录则使用请求头中的 cart_token。",
        "校验 SKU 是否存在且处于上架状态，校验可售量是否大于零（只做提示性校验，不预占库存）。",
        "校验限购规则（如限量款每人限购一双、活动商品单独限购）。",
        "执行 HSET 写入或累加数量，超过单 SKU 上限则截断并提示。",
        "更新角标缓存，发送购物车变更消息用于异步落库与行为埋点。",
    ])

    d.h3("6.4.2 登录后合并游客购物车")
    d.p(
        "合并是购物车最容易出并发问题的操作，必须加锁并保证幂等。"
        "策略上以“数量取较大值而非累加”为默认规则，避免用户在两端各加一次后出现意外的数量翻倍。"
    )
    d.numbered([
        "获取 cart:lock:{userId} 分布式锁，超时时间 3 秒，失败则直接返回用户购物车（合并可延后重试）。",
        "读取游客购物车与用户购物车全量数据。",
        "逐 SKU 合并：用户侧不存在则直接写入；已存在则数量取两者较大值，并受单 SKU 上限约束。",
        "合并后总条目超过上限时，按加入时间倒序保留最新条目。",
        "删除游客购物车 Key，释放锁，发送合并完成消息。",
    ])

    d.h3("6.4.3 购物车展示与失效处理")
    d.p(
        "展示接口需要聚合商品、库存、促销三方数据，是典型的读放大场景，因此采用批量接口 + 本地缓存 + 并行调用来控制延迟。"
    )
    d.table(
        ["异常场景", "展示与处理"],
        [
            ["SKU 已下架或删除", "移入“失效商品”区，不参与结算，提供一键清理与“找相似”入口"],
            ["尺码已售罄", "标记“已售罄”，不可勾选，提供到货提醒订阅（鞋类高频，需重点支持）"],
            ["库存不足但未售罄", "自动把可购数量下调至可售量并提示"],
            ["价格发生变化", "对比快照价展示涨价 / 降价标记，结算按实时价"],
            ["活动已结束", "移除活动标记，按原价参与结算并显式提示"],
        ],
        widths=[4.0, 11.0],
        caption="购物车异常场景处理",
    )

    d.h2("6.5 计价引擎")
    d.p(
        "计价必须收敛为一个独立可复用的引擎，输入是商品行、用户上下文与优惠选择，输出是逐行金额与总额明细。"
        "购物车试算、下单结算、售后退款计算全部走同一实现，规则以责任链方式串行执行，保证顺序稳定可预期。"
    )
    d.numbered([
        "**商品行小计**：单价 × 数量。",
        "**单品级优惠**：限时折扣、会员价、单品券。",
        "**店铺 / 平台级优惠**：满减、多件多折、跨店满减按行金额比例分摊。",
        "**优惠券**：店铺券 → 平台券，按互斥规则与最优组合求解（可配置为用户手选或自动最优）。",
        "**积分抵扣**：受抵扣比例上限约束。",
        "**运费**：按重量体积与地区规则计算，会员包邮权益在此生效。",
        "**税费与分期手续费**：跨境或分期场景补充计算。",
    ])
    d.p(
        "所有金额以“分”为单位用 64 位整型运算，禁止使用浮点。分摊产生的除不尽余数按“最大余额法”分配到明细行，"
        "保证明细金额之和严格等于总额，这一点在退款按行退时至关重要。"
    )

    d.h2("6.6 接口设计")
    d.table(
        ["接口", "方法与路径", "说明"],
        [
            ["加入购物车", "POST /api/v1/cart/items", "参数 skuId、qty；返回角标数量与是否触发限购"],
            ["购物车列表", "GET /api/v1/cart", "返回按店铺分组的有效行、失效行与试算金额"],
            ["修改数量", "PUT /api/v1/cart/items/{skuId}", "幂等，直接设置目标数量而非增量"],
            ["修改尺码", "PUT /api/v1/cart/items/{skuId}/sku", "换码本质是删旧增新，服务端保证原子"],
            ["勾选状态", "PUT /api/v1/cart/selection", "支持单选、全选、按店铺选"],
            ["删除条目", "DELETE /api/v1/cart/items", "支持批量与清空失效商品"],
            ["合并购物车", "POST /api/v1/cart/merge", "登录成功后由客户端调用一次，服务端幂等"],
            ["结算试算", "POST /api/v1/cart/checkout-preview", "传入地址与优惠选择，返回完整金额明细"],
        ],
        widths=[2.6, 5.4, 7.0],
        caption="购物车接口清单",
    )


def chapter_7(d: SpecDocument):
    d.h1("7  订单与交易")

    d.h2("7.1 订单模型")
    d.p(
        "订单采用主子表结构：order_main 存储一次结算产生的整单信息，order_item 存储逐行商品快照。"
        "关键设计是**快照**：下单时把商品标题、图片、尺码、单价、优惠分摊全部落库，"
        "此后商品改价改名都不影响历史订单，这是财务与客诉追溯的基础。"
    )
    d.bullets([
        "**订单号**采用“时间前缀 + 分片后缀 + 序列”的形式（如 20260727 + 用户后 4 位 + 序列），既可读又天然携带路由信息。",
        "**多商家拆单**：一次结算涉及多个商家或多个仓库时，生成一个父单与多个子单，支付以父单维度进行，履约与售后以子单维度进行。",
        "**金额字段**全部为 BIGINT 分，且必须满足 应付 = 商品总额 − 优惠总额 + 运费 的恒等校验，落库前断言。",
    ])

    d.h2("7.2 订单状态机")
    d.p("状态流转必须集中在状态机组件中实现，禁止业务代码散落地更新状态字段；每次流转带上期望的原状态做 CAS 更新，天然防并发与重复。")
    d.table(
        ["状态", "编码", "含义", "允许的下一状态"],
        [
            ["待支付", "CREATED(10)", "已创建，库存已预占", "已支付、已取消、已关闭"],
            ["已支付", "PAID(20)", "支付成功，等待仓库处理", "待发货、退款中"],
            ["待发货", "TO_SHIP(30)", "已生成履约单，拣货中", "已发货、退款中"],
            ["已发货", "SHIPPED(40)", "已出库，物流在途", "已完成、售后中"],
            ["已完成", "COMPLETED(50)", "已签收且超过无理由期", "售后中（限质量问题）"],
            ["已取消", "CANCELLED(60)", "用户取消或超时未支付，库存已释放", "终态"],
            ["退款中", "REFUNDING(70)", "退款审核或退货在途", "已退款、恢复原状态"],
            ["已退款", "REFUNDED(80)", "资金已退回", "终态"],
            ["已关闭", "CLOSED(90)", "异常关闭（风控拦截、支付失败超期）", "终态"],
        ],
        widths=[1.8, 2.4, 5.0, 5.8],
        caption="订单状态机",
    )

    d.h2("7.3 下单流程")
    d.p(
        "下单是全链路中最复杂的写操作，涉及库存、优惠、订单三方数据变更。"
        "本方案不使用跨服务强一致事务，而是通过“预占 + 本地事务 + 事务消息 + 定时补偿”实现最终一致，以换取足够的吞吐与可用性。"
    )
    d.code(
        """
客户端            网关         order-service      inventory    promotion     MQ
  │ 提交订单(幂等token) │              │              │            │          │
  ├────────────────────►├─────────────►│              │            │          │
  │                     │   1. 幂等校验：token 已存在则直接返回原订单           │
  │                     │   2. 风控前置校验：黑名单 / 设备 / 限购              │
  │                     │   3. 地址与商品有效性校验                           │
  │                     │              ├─ 4. 库存预占─►│            │          │
  │                     │              │◄─ 预占单号 ───┤            │          │
  │                     │              ├─ 5. 优惠试算与锁券 ───────►│          │
  │                     │              │◄─ 计价结果 ────────────────┤          │
  │                     │   6. 本地事务：order_main / order_item /             │
  │                     │      local_message 在同一个数据库事务内提交          │
  │                     │              ├─ 7. 投递订单创建事件 ────────────────►│
  │◄───── 订单号 + 应付金额 ───────────┤              │            │          │
  │                     │              │      消费方（全部幂等）：优惠核销确认、
  │ 8. 拉起支付          │              │      埋点、到货提醒清理、推荐特征更新
  ├─────────────────────────────────────►│                                     │
        """,
        caption="下单主流程",
    )
    d.p(
        "任一步骤失败时的回滚策略：库存预占成功但后续失败，则显式调用释放接口，同时依赖预占单的过期时间兜底；"
        "优惠券锁定失败则整单失败并释放库存；本地事务提交后消息投递失败，由定时任务扫描 local_message 表重投，"
        "因此消息消费方必须全部实现幂等。"
    )

    d.h2("7.4 幂等设计")
    d.table(
        ["场景", "幂等键", "实现"],
        [
            ["重复提交订单", "客户端生成的 idempotent_token", "Redis SETNX 占位（TTL 10 分钟）+ 数据库唯一索引双保险，命中则返回首次结果"],
            ["库存预占重复调用", "reserve_no", "Lua 脚本内先判重，数据库预占表主键唯一"],
            ["支付回调重复通知", "渠道流水号 channel_trade_no", "支付单表唯一索引，重复回调直接返回成功"],
            ["消息重复消费", "业务单号 + 消费场景", "消费端维护去重表或用状态机 CAS 天然幂等"],
            ["退款重复发起", "refund_no", "唯一索引 + 状态机校验，已退款状态直接返回"],
        ],
        widths=[3.0, 3.4, 8.6],
        caption="关键幂等场景",
    )

    d.h2("7.5 超时未支付自动取消")
    d.p(
        "订单创建后给出固定支付窗口（常规 30 分钟，限量发售可缩短至 5~10 分钟以加快库存周转）。"
        "实现上以 RocketMQ 延时消息为主通道、定时扫表为兜底通道，双通道都必须幂等。"
    )
    d.bullets([
        "**主通道**：下单成功后投递延时消息，到期消费时以 CAS 方式把状态从 CREATED 改为 CANCELLED，成功则释放库存与优惠券。",
        "**兜底通道**：定时任务每分钟扫描 status = CREATED 且 expire_at < now 的订单（走 idx_status_expire 索引），补偿处理，防止消息丢失。",
        "**与支付竞态**：取消与支付回调可能并发，必须依赖状态机 CAS——先成功者胜；若取消先成功而支付随后到账，则自动触发全额退款流程。",
    ])

    d.h2("7.6 售后与换码")
    d.p(
        "售后设计三类单据：仅退款、退货退款、换货（换码）。其中换码是鞋类的高频场景，"
        "需要在流程中额外锁定目标尺码的库存，否则用户退回旧码后可能发现新码已售罄，体验极差。"
    )
    d.table(
        ["单据类型", "触发时机", "关键处理"],
        [
            ["仅退款", "未发货时用户取消", "校验履约状态未出库 → 释放库存 → 调支付网关退款 → 退还优惠券与积分"],
            ["退货退款", "已收货且在无理由期内", "生成退货物流单 → 仓库质检（鞋类需检查是否穿着、配件与鞋盒是否齐全）→ 入库 → 退款"],
            ["换货（换码）", "尺码不合", "**先预占目标 SKU 库存**（占用有效期覆盖退货在途时间）→ 用户寄回 → 质检通过 → 新码出库 → 若目标码无货则自动转为退款并提示"],
            ["价保", "购买后短期内降价", "按差额生成退款，走同一支付渠道原路退回"],
        ],
        widths=[2.2, 3.4, 9.4],
        caption="售后单据类型",
    )
    d.p(
        "退款金额计算必须复用计价引擎的分摊结果：按行退款时退还该行实付金额（含已分摊的优惠），"
        "整单最后一行退款时补齐因分摊取整产生的余数，确保退款总额恰好等于用户实付总额，不多退也不少退。"
    )

    d.h2("7.7 核心表结构")
    d.code(
        """
CREATE TABLE `order_main` (
  `order_no`        VARCHAR(40) NOT NULL,
  `parent_order_no` VARCHAR(40) NOT NULL DEFAULT '' COMMENT '拆单时的父单号',
  `user_id`         BIGINT      NOT NULL COMMENT '分片键',
  `merchant_id`     BIGINT      NOT NULL DEFAULT 0 COMMENT '0 表示自营',
  `status`          SMALLINT    NOT NULL,
  `goods_amount`    BIGINT      NOT NULL COMMENT '商品总额（分）',
  `discount_amount` BIGINT      NOT NULL DEFAULT 0,
  `freight_amount`  BIGINT      NOT NULL DEFAULT 0,
  `pay_amount`      BIGINT      NOT NULL COMMENT '应付 = 商品 - 优惠 + 运费',
  `paid_amount`     BIGINT      NOT NULL DEFAULT 0,
  `pay_channel`     TINYINT     NOT NULL DEFAULT 0,
  `receiver_cipher` VARBINARY(512) NOT NULL COMMENT '收货信息密文',
  `source`          TINYINT     NOT NULL DEFAULT 1 COMMENT '1App 2小程序 3H5 4PC',
  `activity_type`   TINYINT     NOT NULL DEFAULT 0 COMMENT '0普通 1秒杀 2限量发售 3预售',
  `idempotent_token` VARCHAR(64) NOT NULL,
  `expire_at`       DATETIME(3) NOT NULL COMMENT '支付截止时间',
  `paid_at`         DATETIME(3) DEFAULT NULL,
  `created_at`      DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3),
  `updated_at`      DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3)
                              ON UPDATE CURRENT_TIMESTAMP(3),
  PRIMARY KEY (`order_no`),
  UNIQUE KEY `uk_idem` (`user_id`, `idempotent_token`),
  KEY `idx_user_created` (`user_id`, `created_at` DESC),
  KEY `idx_status_expire` (`status`, `expire_at`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE `order_item` (
  `id`              BIGINT      NOT NULL AUTO_INCREMENT,
  `order_no`        VARCHAR(40) NOT NULL,
  `user_id`         BIGINT      NOT NULL,
  `sku_id`          BIGINT      NOT NULL,
  `spu_id`          BIGINT      NOT NULL,
  `title_snapshot`  VARCHAR(256) NOT NULL,
  `image_snapshot`  VARCHAR(256) NOT NULL,
  `size_desc`       VARCHAR(32) NOT NULL COMMENT '如 US 9.5 / EU 43',
  `qty`             INT         NOT NULL,
  `price_cent`      BIGINT      NOT NULL COMMENT '成交单价',
  `share_discount`  BIGINT      NOT NULL DEFAULT 0 COMMENT '分摊到本行的优惠',
  `actual_amount`   BIGINT      NOT NULL COMMENT '本行实付，退款按此金额',
  `reserve_no`      VARCHAR(40) NOT NULL COMMENT '关联库存预占单',
  PRIMARY KEY (`id`),
  KEY `idx_order` (`order_no`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE `local_message` (
  `id`          BIGINT      NOT NULL AUTO_INCREMENT,
  `biz_no`      VARCHAR(64) NOT NULL,
  `topic`       VARCHAR(64) NOT NULL,
  `payload`     JSON        NOT NULL,
  `status`      TINYINT     NOT NULL DEFAULT 0 COMMENT '0待发送 1已发送 2失败',
  `retry_count` INT         NOT NULL DEFAULT 0,
  `next_retry_at` DATETIME(3) NOT NULL,
  `created_at`  DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3),
  PRIMARY KEY (`id`),
  UNIQUE KEY `uk_biz_topic` (`biz_no`, `topic`),
  KEY `idx_status_retry` (`status`, `next_retry_at`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
        """,
        caption="交易域核心表",
    )


def chapter_8(d: SpecDocument):
    d.h1("8  支付")

    d.h2("8.1 支付渠道规划")
    d.table(
        ["渠道", "适用场景", "接入要点"],
        [
            ["微信支付", "小程序、App、H5 主力渠道", "JSAPI / App / H5 三种下单方式，需区分商户号与appid 绑定关系"],
            ["支付宝", "App、H5 主力渠道", "手机网站支付与 App 支付，RSA2 签名"],
            ["银行卡（聚合收单）", "PC 站与大额订单", "通过聚合支付服务商接入，平台不接触卡号"],
            ["Apple Pay / 云闪付", "iOS 与银联用户体验优化", "受渠道政策约束，作为补充渠道"],
            ["分期 / 信用支付", "高客单价球鞋提升转化", "手续费承担方（平台或用户）需在计价引擎中明确"],
            ["余额与礼品卡", "内部账户支付", "需自建资金账户与流水，注意预付卡合规要求"],
            ["Stripe / PayPal", "跨境业务", "多币种、汇率与结算周期差异，需独立对账"],
        ],
        widths=[2.6, 4.4, 8.0],
        caption="支付渠道规划",
    )

    d.h2("8.2 支付网关抽象")
    d.p(
        "支付网关是典型的“策略 + 适配器”结构：对上暴露与渠道无关的统一接口，对下为每个渠道实现适配器，"
        "新增渠道只需增加适配器与配置，不改动业务代码。"
    )
    d.code(
        """
                    ┌──────────────────────────────────────────┐
   业务方 ────────► │            PaymentGateway (统一接口)      │
 (order/aftersale)  │  createPay / query / closePay / refund    │
                    │  refundQuery / notifyParse                │
                    └───────────────┬──────────────────────────┘
                                    │  按 channelCode 路由 + 灰度权重 + 降级切换
        ┌───────────────┬───────────┴───────────┬────────────────┐
        ▼               ▼                       ▼                ▼
   WechatAdapter   AlipayAdapter          CardAdapter      StripeAdapter
        │               │                       │                │
        └───────────────┴──────── 公共能力层 ───┴────────────────┘
              签名/验签 · 参数组装 · HTTP 重试 · 超时熔断 ·
              渠道错误码归一化 · 全量请求响应日志（脱敏）· 指标上报
        """,
        caption="支付网关分层结构",
    )
    d.bullets([
        "**统一错误码**：把各渠道差异极大的错误码归一为“成功 / 处理中 / 明确失败 / 未知”四类，业务只按四类分支处理，避免渠道细节泄漏。",
        "**渠道路由**：支持按订单金额、客户端类型、地区、渠道健康度动态选择，某渠道故障时自动降权，并在客户端隐藏该入口。",
        "**密钥管理**：商户私钥与 API Key 存放于 KMS 或密钥管理服务，应用启动时拉取到内存，禁止写入代码仓库或配置文件明文。",
    ])

    d.h2("8.3 支付流程")
    d.code(
        """
用户      客户端        payment-service        渠道(微信/支付宝)      order-service
 │  点击支付   │                │                      │                  │
 ├────────────►├─ 创建支付单 ──►│                      │                  │
 │             │                ├─ 1. 校验订单状态与金额（反查订单，不信任入参）│
 │             │                ├─ 2. 幂等：同订单存在处理中支付单则复用      │
 │             │                ├─ 3. 渠道预下单 ─────►│                  │
 │             │◄─ 支付参数 ────┤◄── prepay_id ────────┤                  │
 │  确认支付   ├───────────────── 唤起渠道 SDK ────────►│                  │
 │             │                │                      │                  │
 │             │                │◄── 4. 异步回调(验签) ─┤                  │
 │             │                ├─ 5. 幂等校验 + 金额比对 + 状态机流转       │
 │             │                ├─ 6. 发布支付成功事件 ──────────────────►│
 │             │                │                      │   订单转已支付、
 │             │                │                      │   库存占用转扣减、
 │             │                │                      │   优惠核销、生成履约单
 │             │◄─ 7. 前端轮询/推送支付结果 ────────────┤                  │
 │             │                ├─ 8. 兜底：定时主动查询渠道订单状态         │
        """,
        caption="支付主流程",
    )
    d.p(
        "第 8 步的主动查询是支付可靠性的关键：回调可能因网络或自身故障丢失，因此对处于“处理中”状态的支付单，"
        "按 5 秒、15 秒、30 秒、1 分钟、5 分钟、15 分钟的退避节奏主动查询渠道，直到得到终态或超过最大次数后转人工。"
    )

    d.h2("8.4 回调处理的强制校验")
    d.numbered([
        "**验签**：使用渠道公钥或密钥验证签名，验签失败直接丢弃并告警，绝不处理未验签的报文。",
        "**幂等**：以渠道流水号为唯一键，重复通知直接返回成功响应（必须返回渠道要求的成功格式，否则会被持续重推）。",
        "**金额比对**：回调金额必须与支付单金额严格相等，不等则挂起为差异单并告警，禁止按回调金额覆盖。",
        "**状态机流转**：只允许“处理中 → 成功 / 失败”的合法迁移，用 CAS 更新，返回受影响行数为 0 说明已被处理，直接返回成功。",
        "**先落库后通知**：先在本地事务中更新支付单并写事务消息，再由消息驱动订单流转，避免下游失败导致资金状态与订单状态不一致。",
        "**响应及时**：回调处理必须在渠道超时时间（通常 5 秒）内返回，重活全部异步化。",
    ])

    d.h2("8.5 退款流程")
    d.p(
        "退款遵循“原路退回”原则，同一支付单可发起多笔部分退款，累计退款金额不得超过实付金额，"
        "该约束通过支付单上的 refunded_amount 字段配合条件更新语句在数据库层强制保证。"
    )
    d.bullets([
        "退款单独立建单（pay_refund），以 refund_no 幂等，状态同样为“处理中 / 成功 / 失败”。",
        "渠道退款多为异步结果，需要与支付一样的回调 + 主动查询双通道。",
        "退款失败（如渠道账户余额不足、原交易过期）需转人工处理队列，并对用户可见地展示退款进度。",
        "跨境退款需考虑汇率波动，以原币种原金额退回，差额由平台承担并记账。",
    ])

    d.h2("8.6 对账与差错处理")
    d.p(
        "对账是资金安全的最后防线，任何自动化流程都可能出错，只有对账能发现“系统认为成功但渠道实际未成功”这类隐性问题。"
    )
    d.table(
        ["环节", "做法", "差异类型与处理"],
        [
            ["渠道对账（日切）", "每日拉取渠道账单文件，与本地支付单逐笔比对金额与状态", "长款（渠道有本地无）→ 补记并核查漏单；短款（本地有渠道无）→ 置为失败并退单；金额不符 → 人工介入"],
            ["内部对账", "支付单与订单、订单与库存流水、积分流水与账户余额分别比对", "不一致则生成差错单，按预设规则自动修复或转人工"],
            ["商家结算", "按结算周期汇总已完成订单，扣除佣金、退款与运费后生成结算单", "结算单需商家确认，争议单据单独挂账"],
            ["监控指标", "支付成功率、平均支付耗时、回调延迟、待查询支付单积压量、差错单数量", "任一指标突破阈值即告警，支付成功率下跌是渠道故障最灵敏的信号"],
        ],
        widths=[2.6, 5.4, 7.0],
        caption="对账与差错处理机制",
    )

    d.h2("8.7 资金安全与合规")
    d.bullets([
        "**不接触敏感数据**：银行卡号、CVV、有效期一律不落地不透传，全部走渠道 SDK 或收单页面，从根本上规避 PCI DSS 的高等级要求。",
        "**金额精度**：全链路使用以分为单位的整型，接口契约中显式声明单位，禁止浮点参与金额运算。",
        "**权限隔离**：支付服务使用独立数据库实例与独立账号，仅支付服务可访问；退款接口需二次鉴权与操作审计。",
        "**全量留痕**：所有渠道请求与响应报文脱敏后落日志并保留至法定期限，是资金纠纷举证的依据。",
        "**限额与风控**：单笔、单日、单用户支付限额可配置；异常支付模式（同卡多账户、异地高频）触发风控拦截。",
    ])

    d.h2("8.8 核心表结构")
    d.code(
        """
CREATE TABLE `pay_order` (
  `pay_no`           VARCHAR(40) NOT NULL COMMENT '平台支付单号',
  `order_no`         VARCHAR(40) NOT NULL,
  `user_id`          BIGINT      NOT NULL,
  `channel_code`     VARCHAR(32) NOT NULL COMMENT 'WECHAT / ALIPAY / STRIPE ...',
  `channel_trade_no` VARCHAR(64) NOT NULL DEFAULT '' COMMENT '渠道流水号',
  `amount_cent`      BIGINT      NOT NULL,
  `refunded_amount`  BIGINT      NOT NULL DEFAULT 0,
  `currency`         CHAR(3)     NOT NULL DEFAULT 'CNY',
  `status`           TINYINT     NOT NULL COMMENT '1处理中 2成功 3失败 4已关闭',
  `notify_at`        DATETIME(3) DEFAULT NULL,
  `success_at`       DATETIME(3) DEFAULT NULL,
  `query_count`      INT         NOT NULL DEFAULT 0 COMMENT '主动查询次数',
  `created_at`       DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3),
  PRIMARY KEY (`pay_no`),
  UNIQUE KEY `uk_channel_trade` (`channel_code`, `channel_trade_no`),
  KEY `idx_order` (`order_no`),
  KEY `idx_status_created` (`status`, `created_at`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE `pay_refund` (
  `refund_no`        VARCHAR(40) NOT NULL,
  `pay_no`           VARCHAR(40) NOT NULL,
  `order_no`         VARCHAR(40) NOT NULL,
  `aftersale_no`     VARCHAR(40) NOT NULL,
  `amount_cent`      BIGINT      NOT NULL,
  `channel_refund_no` VARCHAR(64) NOT NULL DEFAULT '',
  `status`           TINYINT     NOT NULL COMMENT '1处理中 2成功 3失败',
  `fail_reason`      VARCHAR(256) NOT NULL DEFAULT '',
  `created_at`       DATETIME(3) NOT NULL DEFAULT CURRENT_TIMESTAMP(3),
  PRIMARY KEY (`refund_no`),
  KEY `idx_pay` (`pay_no`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

-- 累计退款金额的强约束写法（依赖行锁与条件更新，绝不允许超退）
UPDATE pay_order
   SET refunded_amount = refunded_amount + #{refundAmount}
 WHERE pay_no = #{payNo}
   AND status = 2
   AND refunded_amount + #{refundAmount} <= amount_cent;
        """,
        caption="支付域核心表与关键 SQL",
    )


def chapter_9(d: SpecDocument):
    d.h1("9  高并发与性能设计")

    d.h2("9.1 容量估算")
    d.p(
        "容量设计必须从业务数据倒推，而不是凭感觉堆机器。以下以“注册用户 500 万、日活 30 万”的中等规模为基线，"
        "按二八定律估算峰值：即 80% 的请求集中在 20% 的时间窗口（约 4.8 小时）内。"
    )
    d.table(
        ["场景", "业务量假设", "峰值推算", "设计容量（含 3 倍冗余）"],
        [
            ["日常", "日活 30 万，人均 20 次接口请求 = 600 万请求/日",
             "600 万 × 80% ÷ 17280 秒 ≈ 280 QPS", "1,000 QPS"],
            ["大促", "日活提升至 150 万，请求 3,000 万/日",
             "3,000 万 × 80% ÷ 17280 秒 ≈ 1,390 QPS", "4,000 ~ 5,000 QPS"],
            ["秒杀（整点大促）", "20 万人参与，前 10 秒集中涌入，人均 2 次请求",
             "40 万 ÷ 10 秒 = 40,000 QPS（读为主）", "50,000 QPS 读 / 5,000 TPS 写"],
            ["限量发售（抢购）", "10 万人抢 2,000 双，开售 3 秒内完成，人均 1.5 次请求",
             "15 万 ÷ 3 秒 = 50,000 QPS，其中下单写请求约 3 万",
             "60,000 QPS 读 / 10,000 TPS 写"],
        ],
        widths=[2.4, 4.4, 4.2, 4.0],
        caption="容量估算模型",
    )
    d.table(
        ["资源", "估算依据", "初始规格建议"],
        [
            ["应用实例", "单实例（4C8G）按 500 QPS 计算，按峰值除以单机能力再乘冗余", "核心服务各 6~10 个 Pod，配 HPA 自动扩容至 3 倍"],
            ["MySQL", "订单表按日均 3 万单、峰值 5,000 TPS 写入估算，单表控制在 2,000 万行以内", "16C64G 主库 + 2 从；订单库 4 库 × 32 表起步"],
            ["Redis", "购物车 + 库存 + 令牌 + 缓存，按单用户 3KB × 500 万 ≈ 15GB，加缓存约 40GB", "6 主 6 从集群，单节点 16GB"],
            ["Elasticsearch", "SPU 量 50 万，单文档 4KB，含副本约 4GB，查询并发主导资源", "3 数据节点（8C32G）+ 3 主节点"],
            ["消息队列", "峰值消息量按写请求的 3 倍估算", "3 Broker 主从，磁盘按 7 天留存规划"],
            ["带宽与 CDN", "商品图为主，单页约 2MB，日常 600 万 PV", "CDN 峰值带宽按 10Gbps 预留，源站回源比控制在 5% 以内"],
        ],
        widths=[2.2, 6.0, 6.8],
        caption="资源规格估算",
    )

    d.h2("9.2 性能目标（SLO）")
    d.table(
        ["接口 / 场景", "P99 延迟", "可用性", "备注"],
        [
            ["首页与推荐流", "≤ 300 ms", "99.95%", "可降级为静态兜底内容"],
            ["商品详情（含尺码库存）", "≤ 200 ms", "99.99%", "读多写少，多级缓存承载"],
            ["搜索与筛选", "≤ 300 ms", "99.9%", "ES 故障时降级到热门推荐"],
            ["购物车读写", "≤ 150 ms", "99.95%", "Redis 主存"],
            ["结算试算", "≤ 400 ms", "99.95%", "涉及多方聚合，需并行调用"],
            ["提交订单", "≤ 500 ms", "99.99%", "核心链路，不可降级"],
            ["创建支付", "≤ 800 ms", "99.99%", "含渠道网络往返，超时熔断 3 秒"],
            ["支付回调处理", "≤ 200 ms", "99.99%", "必须在渠道超时前返回"],
            ["整体错误率", "—", "< 0.1%", "5xx 与业务异常合计"],
        ],
        widths=[3.6, 2.4, 2.2, 6.8],
        caption="核心链路性能目标",
    )

    d.h2("9.3 多级缓存")
    d.p(
        "商品浏览类请求占全站流量的 80% 以上，把这部分流量在尽量靠前的层级拦截掉，是最高性价比的优化手段。"
        "缓存分四级，请求逐级回源，命中即返回。"
    )
    d.table(
        ["层级", "载体", "缓存内容", "有效期", "预期命中率"],
        [
            ["L0 客户端", "App / 浏览器本地", "静态资源、码表、类目树", "分钟至天级", "—"],
            ["L1 CDN 与边缘", "CDN 节点", "图片、视频、静态化的商品详情片段", "小时至天级", "≥ 90%（静态资源）"],
            ["L2 进程内", "Caffeine", "类目、品牌、码表、活动配置等极热小数据", "5 ~ 60 秒", "≥ 80%"],
            ["L3 分布式", "Redis Cluster", "SPU 详情、SKU 库存位图、用户会话、购物车", "5 ~ 30 分钟（加随机抖动）", "≥ 95%"],
            ["L4 数据库", "MySQL / ES", "权威数据", "—", "承接 ≤ 5% 流量"],
        ],
        widths=[2.0, 2.4, 5.0, 3.0, 2.6],
        caption="多级缓存分层",
    )

    d.h3("9.3.1 缓存一致性")
    d.bullets([
        "**更新策略**：采用 Cache-Aside，写数据库后删除缓存（而非更新缓存），下次读时回源重建，避免并发写导致脏数据。",
        "**延迟双删**：写库删缓存后，再通过延时消息（约 500 毫秒）二次删除，覆盖“读请求在删除后、写入前回源”的时间窗。",
        "**binlog 兜底**：订阅数据库 binlog 异步失效缓存，作为业务代码漏删时的最终保障，同时驱动 ES 与本地缓存刷新。",
        "**本地缓存刷新**：进程内缓存通过配置中心或消息广播主动失效，容忍秒级不一致，仅用于变更极少的数据。",
        "**库存例外**：库存不走通用缓存策略，由库存中心以 Redis 为准并配合对账任务，缓存即权威读源。",
    ])

    d.h3("9.3.2 穿透、击穿、雪崩三防")
    d.table(
        ["问题", "现象", "对策"],
        [
            ["缓存穿透", "查询不存在的 ID，每次都打到数据库", "空值缓存（短 TTL 如 60 秒）+ 布隆过滤器拦截非法 ID + 参数合法性校验"],
            ["缓存击穿", "单个热点 Key 过期瞬间大量请求同时回源", "互斥重建（Redis 分布式锁或本地锁，只放一个请求回源）+ 热点 Key 逻辑过期后台异步刷新，永不物理过期"],
            ["缓存雪崩", "大批 Key 同时过期或 Redis 集群故障", "TTL 加随机抖动（基础值 ± 20%）+ 集群多分片分散 + 熔断降级到兜底数据 + 定时预热"],
            ["热点 Key 倾斜", "爆款 SKU 集中在单个分片，该分片 CPU 打满", "本地缓存吸收 + 热点 Key 多副本打散（key#1..key#N 随机读）+ 热点自动探测与动态提升"],
            ["大 Key", "单 Key 数据过大导致网络阻塞", "拆分结构、限制集合元素数量、监控内存分布并告警"],
        ],
        widths=[2.0, 4.4, 8.6],
        caption="缓存典型问题与对策",
    )

    d.h2("9.4 数据库优化")

    d.h3("9.4.1 读写分离")
    d.p(
        "写走主库，读按业务容忍度分流到从库。关键约束是主从延迟：下单后立即查询订单详情这类“写后读”场景必须强制走主库，"
        "在框架层通过注解或线程上下文标记实现，否则会出现“下单成功却查不到订单”的严重体验问题。"
    )

    d.h3("9.4.2 分库分表")
    d.table(
        ["表", "分片键", "分片规模", "理由与配套方案"],
        [
            ["order_main / order_item", "user_id", "4 库 × 32 表（共 128 表）",
             "C 端查询绝大多数带 user_id，分片键选它可避免跨片查询；订单号中冗余用户后缀，使按单号查询也能路由到唯一分片"],
            ["pay_order / pay_refund", "user_id（与订单一致）", "2 库 × 16 表", "与订单同规则，便于关联排查"],
            ["cart_item", "user_id", "1 库 × 16 表", "Redis 为主存，MySQL 仅作备份与分析"],
            ["inventory", "不分片（按 SKU 主键）", "单库单表 + 高配实例", "数据量可控（SKU 量级），保持单表以便事务与一致性"],
            ["user", "user_id", "2 库 × 16 表", "写少读多，配合 Redis 缓存"],
        ],
        widths=[3.0, 3.0, 3.0, 6.0],
        caption="分库分表方案",
    )
    d.bullets([
        "**跨分片查询**：商家后台与运营后台按店铺、时间、状态查询，通过订单数据异构到 Elasticsearch 解决，不在分片库上做全表扫描。",
        "**分布式 ID**：雪花算法（含机房位与机器位），保证趋势递增以利于索引写入性能。",
        "**扩容方案**：初期即按 128 表规划（远超当期需要），扩容只需增加库、迁移整表，无需重新哈希，避免二次分片的巨大成本。",
        "**归档**：超过 2 年的订单迁移至归档库与对象存储，线上表保持轻量。",
    ])

    d.h3("9.4.3 SQL 与索引规范")
    d.bullets([
        "所有线上查询必须走索引，禁止全表扫描；上线前用 EXPLAIN 检查执行计划，type 不得为 ALL。",
        "禁止 SELECT *，禁止在 WHERE 条件的字段上使用函数或隐式类型转换（会导致索引失效）。",
        "分页禁止深偏移（LIMIT 100000, 20），改用游标分页（WHERE id > last_id ORDER BY id LIMIT 20）。",
        "禁止大事务与长事务，单事务内 SQL 不超过 10 条、执行时间不超过 1 秒；禁止在事务中调用远程接口。",
        "禁止外键与存储过程，约束在应用层保证，便于分库分表与迁移。",
        "连接池按 CPU 核数配置（通常核数 × 2 + 磁盘数），过大的连接池反而降低吞吐。",
    ])

    d.h2("9.5 异步化与削峰")
    d.p(
        "同步链路上只保留“用户必须立刻知道结果”的操作，其余全部异步。以下单为例，同步只做幂等校验、风控、库存预占、计价与落库五件事，"
        "而积分、消息推送、推荐特征更新、数据埋点、到货提醒清理全部通过消息异步完成。"
    )
    d.table(
        ["操作", "同步 / 异步", "说明"],
        [
            ["库存预占", "同步", "决定能否下单，必须同步"],
            ["优惠券锁定", "同步", "影响金额，必须同步"],
            ["订单落库", "同步", "用户需拿到订单号"],
            ["优惠券核销确认", "异步", "支付成功后由事件驱动"],
            ["积分发放", "异步", "且延迟到售后期结束后入账"],
            ["履约单生成", "异步", "支付成功事件驱动，秒级延迟可接受"],
            ["消息推送与短信", "异步", "失败可重试，不影响主流程"],
            ["埋点与数仓同步", "异步", "走独立管道，与业务解耦"],
        ],
        widths=[3.4, 2.6, 9.0],
        caption="下单链路同步与异步边界",
    )
    d.bullets([
        "**削峰**：秒杀与发售场景把下单请求先写入消息队列，由消费端按数据库可承受的速率匀速处理，前端展示“排队中”并轮询结果。",
        "**消费端保护**：消费并发数与数据库连接池匹配，堆积时优先扩消费实例而非加大单实例并发。",
        "**消息可靠性**：生产端用事务消息或本地消息表，消费端幂等 + 手动确认 + 死信队列，死信必须有告警与人工处理入口。",
    ])

    d.h2("9.6 限流、熔断与降级")
    d.table(
        ["维度", "策略", "阈值示例"],
        [
            ["网关全局", "总入口 QPS 限流，超出直接返回排队提示", "按压测水位的 80% 设定"],
            ["接口级", "按接口独立配额，防止单接口打满全站资源", "下单 5,000 TPS，详情 50,000 QPS"],
            ["用户级", "同一 user_id 的写操作频率限制", "下单 5 次/分钟，加购 60 次/分钟"],
            ["IP 与设备级", "识别脚本与黄牛的第一道闸门", "同 IP 100 请求/分钟，同设备 20 次下单/天"],
            ["资源级", "数据库连接、线程池、下游调用并发数隔离", "按舱壁模式为每个下游分配独立线程池"],
            ["熔断", "下游错误率或慢调用比例超阈值时快速失败", "错误率 > 50% 且请求数 > 20，熔断 10 秒后半开探测"],
        ],
        widths=[2.4, 5.6, 7.0],
        caption="限流与熔断策略",
    )
    d.p("限流算法上，入口层用令牌桶允许一定突发，写接口用滑动窗口精确计数，秒杀场景用 Redis + Lua 实现集群维度的精确配额。")
    d.table(
        ["等级", "触发条件", "降级动作", "用户感知"],
        [
            ["一级（轻）", "非核心服务超时率上升", "关闭推荐、榜单、评价数、浏览记录", "页面模块变少，主流程正常"],
            ["二级（中）", "核心接口延迟逼近 SLO 上限", "商品详情走静态兜底、搜索降级到缓存热门结果、关闭价格试算实时性", "部分数据略有延迟"],
            ["三级（重）", "数据库或缓存出现故障", "只保留浏览与已下单订单查询，暂停加购与下单，展示排队页", "无法下单，有明确提示"],
            ["四级（极端）", "机房级故障", "切流至另一可用区，静态兜底页 + 公告", "短时不可用后恢复"],
        ],
        widths=[2.0, 3.6, 6.4, 3.0],
        caption="分级降级预案",
    )
    d.note("所有降级开关必须支持配置中心热生效，并在日常演练中验证，未演练过的开关等同于不存在。")

    d.h2("9.7 限量发售专项方案")
    d.p(
        "限量球鞋发售是鞋类电商最极端的高并发场景：数万至数十万用户在同一秒争夺几百至几千双鞋，"
        "写请求高度集中在极少数 SKU 上，同时黄牛会使用脚本与设备农场发起攻击。这个场景必须独立设计，不能与常规下单共用链路。"
    )

    d.h3("9.7.1 发售形式选择")
    d.table(
        ["形式", "机制", "优点", "代价"],
        [
            ["先到先得（抢购）", "开售瞬间拼手速，库存扣完即止", "刺激性强，话题度高", "瞬时压力最大，黄牛脚本优势明显"],
            ["抽签发售（Raffle）", "报名窗口内登记，截止后按规则抽取中签者", "**把峰值压力从 1 秒摊平到数小时**，公平性更好，风控有充足时间介入", "即时性弱，需处理中签后放弃购买的库存回流"],
            ["预售 / 定金", "先付定金锁定资格，后续付尾款", "资金前置，可按需生产", "履约周期长，退定金纠纷"],
            ["会员优先购", "按会员等级或消费历史分批开放", "提升忠诚度，天然分流", "新用户体验受限"],
        ],
        widths=[2.4, 4.4, 4.6, 3.6],
        caption="限量发售形式对比",
    )
    d.p(
        "**推荐策略**：优先采用抽签制，它在技术上把不可控的脉冲流量转化为可控的批处理任务，是应对该场景性价比最高的手段；"
        "对确实需要抢购形式的活动，再采用下面的技术方案硬扛。"
    )

    d.h3("9.7.2 抢购形式的技术方案")
    d.p("整体思路是把请求层层过滤，让真正到达数据库的写请求数量与库存量同一个量级，而不是与参与人数同一个量级。")
    d.numbered([
        "**流量隔离**：发售服务独立部署、独立数据库与独立 Redis 分片，即使被打满也不影响常规交易，这是最重要的一条。",
        "**页面静态化与预热**：发售页面全部静态化推送至 CDN，倒计时由客户端本地计算（服务端只下发一次校准时间戳），页面不产生动态请求。",
        "**开售时间打散**：不同商品的开售时间错开秒级偏移，客户端加入 0~1 秒随机抖动，避免绝对同一时刻的尖峰。",
        "**资格前置**：开售前完成资格校验（实名、会员等级、历史行为评分、答题或验证码），把不合格用户在开售前就过滤掉，开售时只放行持有效资格令牌者。",
        "**排队令牌**：网关按库存量的 N 倍（如 10 倍）发放排队令牌，无令牌请求直接返回“已售罄”，从入口就把 90% 以上的流量挡在业务层之外。",
        "**Redis 原子扣减**：持令牌请求进入库存扣减，Lua 脚本在单分片内原子完成判断与扣减；库存扣完后在本地缓存与 Redis 同时打上“售罄标记”，后续请求在应用层直接短路返回，不再访问 Redis。",
        "**请求合并**：单机内把同 SKU 的扣减请求按毫秒级窗口合并成一次批量扣减，可将 Redis 请求量降低一个数量级。",
        "**异步下单**：扣减成功后仅写入消息队列并立即返回“抢购成功，正在生成订单”，订单落库由消费端匀速完成，客户端轮询或长连接获取结果。",
        "**支付窗口收紧**：发售订单支付窗口缩短至 5~10 分钟，超时即释放库存并按候补名单顺序补位，最大化售出率。",
        "**兜底**：库存扣减成功但订单生成失败时，必须有补偿任务归还库存并通知用户；这类差错的监控告警必须是最高优先级。",
    ])
    d.code(
        """
请求漏斗（以 10 万人抢 2,000 双为例）

  100,000 人  ─►  客户端本地校验（倒计时未到直接拦截、按钮防重复点击）
   ~60,000    ─►  CDN / WAF 层：脚本特征、异常 UA、IP 黑名单拦截
   ~30,000    ─►  网关：资格令牌校验（无令牌直接返回售罄）
   ~20,000    ─►  排队令牌（库存 10 倍 = 20,000 个），其余快速失败
   ~20,000    ─►  应用层售罄标记短路（本地缓存，无网络开销）
    ~5,000    ─►  Redis Lua 原子扣减（请求合并后实际约 500 次 Redis 调用）
    ~2,000    ─►  消息队列 → 匀速落库（数据库实际承压 < 500 TPS）
    ~2,000    ─►  订单创建成功，进入支付
        """,
        caption="抢购请求漏斗与逐层收敛",
    )

    d.h3("9.7.3 黄牛防控")
    d.bullets([
        "**设备指纹**：综合硬件信息、传感器、行为轨迹生成设备唯一标识，识别模拟器、群控与改机工具。",
        "**行为评分**：结合账号年龄、历史成交、真实浏览时长、加购路径等特征给出可信度分，低分账号不发放资格令牌。",
        "**关联识别**：同设备多账号、同收货地址多账号、同支付账户多下单、IP 段聚集，构建关联图谱批量识别团伙。",
        "**限购**：按账号、设备、收货地址、支付账户四个维度同时限购，任一维度超限即拦截。",
        "**抽签加权**：以消费历史与账号真实性作为中签权重，从机制上而非技术上削弱黄牛收益。",
        "**事后处置**：中签后放弃、异地批量收货、二级市场倒卖特征明显的账号进入观察名单，取消后续发售资格。",
    ])

    d.h2("9.8 压测与容量水位")
    d.bullets([
        "**全链路压测**：在生产环境使用影子库表与压测标记流量，覆盖真实的网络、缓存与中间件路径；单接口压测无法暴露链路瓶颈。",
        "**压测数据**：构造与真实分布一致的数据（含热点 SKU 倾斜），避免均匀分布掩盖热点问题。",
        "**水位标准**：日常运行 CPU 水位不超过 40%，峰值不超过 70%；数据库连接使用率不超过 60%；Redis 内存使用率不超过 70%。",
        "**容量结论**：每次压测输出单机极限 QPS 与拐点（延迟开始非线性增长的点），扩容按拐点的 60% 作为单机额定值计算。",
        "**混沌演练**：定期注入故障（杀实例、断网、Redis 主节点故障、数据库主从切换、下游超时），验证熔断降级与自动恢复是否真的生效。",
    ])

    d.h2("9.9 弹性伸缩")
    d.p(
        "常规流量波动由 Kubernetes HPA 按 CPU 与自定义指标（QPS、消息堆积量）自动伸缩；"
        "可预期的大促与发售采用**定时预扩容**，在活动开始前完成扩容与预热，绝不依赖活动开始后的自动扩容——"
        "因为扩容与 JVM 预热需要时间，而脉冲流量只有几秒钟。"
    )


def chapter_10(d: SpecDocument):
    d.h1("10  可用性、容灾与可观测性")

    d.h2("10.1 高可用设计")
    d.table(
        ["层面", "措施", "目标"],
        [
            ["实例级", "所有服务至少 3 副本，跨节点反亲和调度；健康检查区分存活探针与就绪探针", "单实例故障用户无感"],
            ["可用区级", "同城双可用区对等部署，流量按权重分发，任一可用区可承载全量", "单可用区故障 RTO < 5 分钟"],
            ["数据库", "一主两从跨可用区 + 半同步复制，MHA / 云托管自动切换", "RPO 接近 0，RTO < 1 分钟"],
            ["缓存", "Redis Cluster 每分片主从跨可用区，故障自动 failover；应用侧允许缓存不可用时降级回源", "缓存故障不导致全站不可用"],
            ["消息", "Broker 多副本，生产端失败本地落盘重试", "消息不丢"],
            ["地域级", "异地灾备集群，数据异步复制，定期演练切换", "RPO < 5 分钟，RTO < 60 分钟"],
            ["依赖治理", "强弱依赖分级，弱依赖全部设超时与熔断，禁止无超时的远程调用", "弱依赖故障不扩散"],
        ],
        widths=[2.2, 8.0, 4.8],
        caption="高可用措施",
    )

    d.h2("10.2 可观测性")
    d.p(
        "可观测性建设的判断标准很实际：线上出问题时，能否在 5 分钟内定位到是哪个服务、哪个接口、哪个依赖出了问题。"
        "为此需要指标、日志、链路三者打通，且能通过同一个 trace_id 串联。"
    )
    d.table(
        ["支柱", "工具", "采集内容", "关键约定"],
        [
            ["指标 Metrics", "Prometheus + Grafana", "QPS、延迟分位数、错误率、饱和度（CPU / 内存 / 连接池 / 队列堆积）", "统一按 RED（请求量、错误、时延）与 USE（利用率、饱和、错误）建模"],
            ["日志 Logging", "Loki 或 ELK", "结构化 JSON 日志，含 trace_id、user_id、order_no 等业务标识", "禁止打印敏感信息，日志级别可动态调整"],
            ["链路 Tracing", "SkyWalking 或 OpenTelemetry", "跨服务调用链、数据库与缓存耗时、消息投递与消费", "trace_id 全链路透传，包含客户端与网关"],
            ["业务监控", "自定义指标看板", "下单量、支付成功率、库存扣减失败率、购物车转化、发售中签率", "**业务指标异常往往比技术指标更早暴露问题**"],
        ],
        widths=[2.2, 3.2, 5.2, 4.4],
        caption="可观测性三支柱",
    )

    d.h2("10.3 告警规则")
    d.table(
        ["告警项", "阈值", "级别", "响应动作"],
        [
            ["支付成功率下跌", "低于近 7 日同时段均值的 90%", "P0", "立即排查渠道，必要时切换渠道路由"],
            ["下单接口错误率", "> 1% 持续 2 分钟", "P0", "查看链路定位失败环节，评估是否降级"],
            ["核心接口 P99 延迟", "超出 SLO 1.5 倍持续 3 分钟", "P1", "检查数据库慢查询与缓存命中率"],
            ["库存扣减失败率", "> 0.5%", "P0", "检查 Redis 与库存对账差异"],
            ["库存对账差异", "任一 SKU 出现差异", "P1", "以数据库为准修正并追溯原因"],
            ["消息堆积", "单主题堆积 > 10 万条或延迟 > 5 分钟", "P1", "扩容消费实例，检查消费异常"],
            ["数据库主从延迟", "> 3 秒", "P1", "检查大事务与批量操作，必要时读流量回主库"],
            ["支付待查询单积压", "> 100 笔", "P1", "检查渠道可用性与查询任务是否正常"],
            ["差错单新增", "单日 > 10 笔", "P2", "财务与研发联合排查"],
        ],
        widths=[3.4, 4.2, 1.6, 5.8],
        caption="核心告警规则",
        align_center_cols=(2,),
    )
    d.note("告警必须可执行且低噪音。持续误报的告警会训练团队忽略告警，比没有告警更危险，因此需定期复盘并清理无效规则。")


def chapter_11(d: SpecDocument):
    d.h1("11  安全与风控")

    d.h2("11.1 应用安全")
    d.table(
        ["风险", "防护措施"],
        [
            ["SQL 注入", "全面使用参数化查询与 ORM，禁止字符串拼接 SQL；WAF 规则兜底"],
            ["XSS 与 CSRF", "输出转义、CSP 响应头；写操作使用 Token 校验且不依赖 Cookie 自动携带凭证"],
            ["越权访问", "服务层强制资源归属校验；对外 ID 混淆，避免顺序可枚举"],
            ["接口被刷与爬虫", "签名校验（含时间戳与随机数防重放）、多维限流、设备指纹、行为验证码"],
            ["敏感数据泄露", "手机号 / 地址 / 身份证加密存储，接口默认脱敏返回，日志脱敏，批量导出走审批"],
            ["文件上传漏洞", "校验类型与大小、重命名存储、独立域名提供访问、不解析执行"],
            ["依赖组件漏洞", "SCA 扫描接入 CI，高危漏洞阻断发布；镜像基线定期更新"],
            ["密钥泄露", "所有密钥走 KMS 或密钥管理服务，代码仓库接入敏感信息扫描（pre-commit + CI 双重检查）"],
        ],
        widths=[3.2, 11.8],
        caption="应用安全防护清单",
    )

    d.h2("11.2 业务风控")
    d.p(
        "风控引擎以“规则 + 名单 + 模型”三层协作：规则处理确定性场景（限购、频率），"
        "名单处理已识别的坏用户，模型处理灰度地带。风控必须作为独立服务并支持毫秒级同步判定与异步补充判定两种模式。"
    )
    d.table(
        ["场景", "风险", "风控策略"],
        [
            ["注册", "批量养号", "手机号号段风险库、设备指纹去重、注册频率限制、行为验证"],
            ["登录", "撞库、账号盗用", "异常地理位置与设备变更二次验证，风险登录强制改密"],
            ["优惠券与活动", "刷券套利", "同设备同地址关联识别、券使用与账号画像匹配度校验"],
            ["限量发售", "黄牛脚本与团伙", "见 9.7.3，四维限购 + 关联图谱 + 抽签加权"],
            ["支付", "盗卡、洗钱", "支付账户与收货信息关联异常检测、大额与异地支付人工复核"],
            ["售后", "恶意退货、调包", "退货质检留证（开箱录像 + 一物一码比对）、高退货率账号标记"],
            ["评价与社区", "刷评、违规内容", "机器审核 + 人工抽检，交易真实性校验"],
        ],
        widths=[2.4, 3.6, 9.0],
        caption="业务风控场景",
    )
    d.note("鞋类的“调包退货”是行业性痛点：一物一码（鞋标绑定唯一码）加出库前后的影像留证，是处理这类纠纷时唯一有效的证据链。")


def chapter_12(d: SpecDocument):
    d.h1("12  研发与交付")

    d.h2("12.1 环境规划")
    d.table(
        ["环境", "用途", "数据", "访问控制"],
        [
            ["开发环境（dev）", "日常开发自测", "构造数据，可随意重置", "研发全员"],
            ["测试环境（test）", "功能测试与联调", "脱敏数据", "研发与测试"],
            ["预发环境（staging）", "与生产同配置的验证环境，连生产只读依赖或影子库", "生产脱敏快照", "受限，需申请"],
            ["生产环境（prod）", "对外服务", "真实数据", "严格审批，跳板机 + 审计"],
        ],
        widths=[2.6, 5.4, 3.6, 3.4],
        caption="环境规划",
    )

    d.h2("12.2 CI / CD 与发布策略")
    d.numbered([
        "**提交阶段**：代码提交触发编译、单元测试、静态扫描（代码规范、安全漏洞、依赖组件），任一失败阻断合并。",
        "**构建阶段**：合并到主干后构建不可变镜像并打上版本标签，镜像一经构建即在各环境间流转，不重复构建。",
        "**部署阶段**：测试与预发自动部署；生产部署需审批，采用滚动更新并配合就绪探针，确保流量只进入已就绪实例。",
        "**发布策略**：默认金丝雀发布，先放 1% 流量观察核心指标 10 分钟，再按 10% → 50% → 100% 推进；大版本或数据结构变更采用蓝绿发布以便快速回切。",
        "**特性开关**：新功能以开关控制，代码先上线但功能后开启，让“发布”与“上线”解耦，出问题时关开关即可，无需回滚代码。",
        "**数据库变更**：与代码发布解耦，遵循先兼容后清理的两阶段做法（加字段不删字段、双写过渡、确认无引用后再清理），保证任意时刻新旧版本代码都能正常工作。",
        "**回滚**：任何发布必须具备一键回滚能力，回滚过程不依赖人工记忆步骤。",
    ])

    d.h2("12.3 测试策略")
    d.table(
        ["类型", "覆盖重点", "要求"],
        [
            ["单元测试", "计价引擎、状态机、库存扣减、金额分摊等纯逻辑", "核心域行覆盖率不低于 70%，金额与状态流转必须有边界用例"],
            ["接口测试", "各服务对外契约", "接入 CI 自动回归，契约变更需双向兼容验证"],
            ["集成测试", "下单支付全链路、售后换码全链路", "覆盖正常流与关键异常流（支付失败、超时取消、库存不足）"],
            ["并发测试", "库存扣减、优惠券核销、购物车合并", "**多线程并发用例是发现超卖与超发的唯一可靠手段**，必须专项覆盖"],
            ["性能测试", "核心接口与全链路", "每次大版本前执行，输出容量结论"],
            ["混沌测试", "依赖故障、中间件故障、实例故障", "定期演练并记录恢复时间"],
            ["安全测试", "渗透测试与漏洞扫描", "上线前一次，日常自动化扫描"],
        ],
        widths=[2.2, 5.4, 7.4],
        caption="测试策略",
    )


def chapter_13(d: SpecDocument):
    d.h1("13  实施路径")

    d.p(
        "实施按能力依赖关系划分为四个阶段，每个阶段以“可独立验证的交付物”作为结束标志，而不以工时衡量。"
        "阶段之间存在硬依赖：后一阶段的能力必须建立在前一阶段稳定运行的基础上，跳过会带来返工成本。"
    )
    d.table(
        ["阶段", "目标", "交付物", "前置依赖", "退出标准"],
        [
            ["阶段一：交易闭环",
             "打通用户可以下单并付款的最短路径",
             "用户注册登录、商品与 SKU 管理、库存中心（含原子扣减）、购物车、下单、单一支付渠道、基础订单管理后台",
             "基础设施（K8s、MySQL、Redis、MQ、网关）就绪",
             "全链路集成测试通过；并发测试证明不超卖；支付可对账"],
            ["阶段二：完整体验",
             "补齐商品发现与售后能力，具备正式对外运营条件",
             "搜索与筛选、码表与尺码推荐、多支付渠道、售后三类单据（含换码）、履约与物流对接、会员积分、可观测平台与告警",
             "阶段一稳定运行",
             "核心接口达成 SLO；告警规则上线且无高噪音；售后流程端到端验证"],
            ["阶段三：并发与营销",
             "具备承接大促与限量发售的能力",
             "多级缓存与热点治理、订单分库分表、限流熔断降级体系、优惠券与满减、秒杀与限量发售服务、风控引擎、全链路压测能力",
             "阶段二完成且监控完备（无监控的压测没有意义）",
             "压测达到设计容量；降级预案演练通过；一次真实小规模发售无故障"],
            ["阶段四：精细化与稳定性",
             "提升转化与运营效率，强化稳定性",
             "个性化推荐、商家入驻与结算、数据看板与实时报表、同城双活与异地灾备、混沌工程常态化、成本优化",
             "阶段三完成",
             "灾备切换演练通过；核心指标可自助分析；单位订单成本下降"],
        ],
        widths=[2.2, 2.8, 4.4, 2.6, 3.0],
        caption="分阶段实施路径",
    )
    d.p(
        "并行建议：可观测性与 CI/CD 不应作为独立阶段排在后面，而应在阶段一就随第一个服务同步建立。"
        "没有监控的系统在阶段三会因为无法定位问题而严重拖慢进度，这是实践中最常见的返工来源。"
    )


def chapter_14(d: SpecDocument):
    d.h1("14  风险与应对")
    d.table(
        ["风险", "影响", "概率", "应对措施"],
        [
            ["超卖", "用户已付款却无货，赔付与口碑双重损失", "中",
             "Redis 原子扣减 + 数据库非负约束 + 定时对账三重保障；并发测试专项覆盖；预留安全库存"],
            ["支付资金不一致", "少收或多退，财务损失与合规风险", "中",
             "回调强制验签与金额比对；日切对账；差错单人工闭环；金额全整型运算"],
            ["限量发售被黄牛占据", "真实用户抢不到，社区舆情恶化", "高",
             "优先采用抽签制；四维限购；设备指纹与关联图谱；事后处置与资格取消"],
            ["缓存击穿导致数据库雪崩", "全站不可用", "中",
             "互斥重建 + 逻辑过期 + TTL 抖动；数据库连接池隔离；熔断降级到静态兜底"],
            ["热点 SKU 打满单个 Redis 分片", "该分片相关功能全部超时", "中",
             "本地缓存吸收 + 热点 Key 多副本打散 + 热点自动探测；发售商品独立分片"],
            ["尺码数据错误导致大量退换", "履约成本激增，用户信任下降", "中",
             "码表由专人维护并双人复核；偏码数据由售后原因自动校准；上新时强制校验尺码完整性"],
            ["第三方渠道故障（支付、物流、短信）", "下单或收货链路中断", "高",
             "每类能力至少两家供应商；健康度自动降权切换；故障时前端隐藏该入口并明确提示"],
            ["分库分表后跨维度查询困难", "运营与商家后台不可用或拖垮数据库", "中",
             "订单异构到 Elasticsearch；后台查询强制走异构索引并限制时间范围"],
            ["数据库容量与性能触顶", "写入变慢，最终影响下单", "中",
             "初期即按远超需求的表数规划；历史数据归档；容量水位纳入月度复盘"],
            ["个人信息合规风险", "监管处罚与整改", "低",
             "最小必要采集；加密存储与脱敏展示；提供注销与导出通道；权限审计"],
            ["团队对复杂链路理解不一致", "实现偏离设计，隐性缺陷增多", "高",
             "关键链路（下单、支付、库存）设计评审 + 代码走查；文档与代码同步更新；核心模块设置 owner"],
        ],
        widths=[2.8, 3.4, 1.4, 7.4],
        caption="风险登记与应对",
        align_center_cols=(2,),
    )


def appendix(d: SpecDocument):
    d.h1("附录 A  核心接口清单")
    d.table(
        ["域", "接口", "方法与路径", "幂等"],
        [
            ["用户", "发送验证码", "POST /api/v1/auth/sms-code", "否（限流）"],
            ["用户", "登录", "POST /api/v1/auth/login", "否"],
            ["用户", "刷新令牌", "POST /api/v1/auth/refresh", "否（轮换）"],
            ["用户", "尺码档案", "GET / PUT /api/v1/user/shoe-profile", "是"],
            ["商品", "商品详情（含尺码矩阵）", "GET /api/v1/spu/{spuId}", "是"],
            ["商品", "尺码换算", "GET /api/v1/size/convert", "是"],
            ["商品", "尺码推荐", "GET /api/v1/size/recommend", "是"],
            ["搜索", "搜索与筛选", "GET /api/v1/search", "是"],
            ["库存", "批量查询可售量", "POST /api/v1/inventory/batch-query", "是"],
            ["库存", "预占 / 释放 / 确认", "POST /api/v1/inventory/reserve|release|commit", "是（reserve_no）"],
            ["购物车", "见 6.6 节", "/api/v1/cart/**", "多数是"],
            ["交易", "提交订单", "POST /api/v1/orders", "是（token）"],
            ["交易", "订单详情与列表", "GET /api/v1/orders/{orderNo}", "是"],
            ["交易", "取消订单", "POST /api/v1/orders/{orderNo}/cancel", "是"],
            ["支付", "创建支付", "POST /api/v1/payments", "是（order_no）"],
            ["支付", "查询支付状态", "GET /api/v1/payments/{payNo}", "是"],
            ["支付", "渠道回调", "POST /api/v1/payments/notify/{channel}", "是（渠道流水号）"],
            ["售后", "申请售后", "POST /api/v1/aftersales", "是"],
            ["发售", "发售日历", "GET /api/v1/release/calendar", "是"],
            ["发售", "报名抽签", "POST /api/v1/release/{activityId}/enroll", "是"],
            ["发售", "抢购下单", "POST /api/v1/release/{activityId}/seize", "是（token）"],
        ],
        widths=[1.6, 4.0, 6.4, 3.0],
        caption="核心接口清单",
    )

    d.h1("附录 B  设计要点速查")
    d.table(
        ["主题", "一句话结论"],
        [
            ["金额", "全链路以“分”为单位的 64 位整型，禁止浮点，分摊余数用最大余额法补齐"],
            ["库存", "Redis Lua 原子预扣 + 数据库非负约束 + 定时对账，三者缺一不可"],
            ["幂等", "凡是写接口都要有幂等键，凡是消息消费都要幂等"],
            ["状态", "状态流转一律 CAS（带期望原状态更新），不查后改"],
            ["缓存", "写库删缓存 + 延迟双删 + binlog 兜底；库存不适用通用缓存策略"],
            ["事务", "不追求跨服务强一致，用预占 + 本地消息表 + 补偿实现最终一致"],
            ["分片", "订单以 user_id 为分片键，运营侧查询走 Elasticsearch 异构索引"],
            ["发售", "优先抽签制；抢购则用漏斗逐层收敛，让数据库只承接与库存同量级的写请求"],
            ["降级", "每个非核心功能都有开关，且必须演练过"],
            ["快照", "订单必须保存商品与金额快照，历史订单不受商品变更影响"],
            ["尺码", "以脚长毫米为换算基准，偏码数据由售后原因反哺校准"],
            ["超时", "延时消息为主 + 定时扫表兜底，两条通道都幂等"],
        ],
        widths=[2.6, 12.4],
        caption="设计要点速查表",
    )

    d.h1("附录 C  文档修订记录")
    d.table(
        ["版本", "修订内容", "状态"],
        [
            ["V1.0", "首次输出，覆盖架构、用户、商品库存、购物车、订单、支付、高并发、可观测、安全、实施路径", "评审稿"],
        ],
        widths=[2.2, 10.4, 2.4],
        caption="修订记录",
    )


def main():
    d = SpecDocument()
    d.footer_page_number()
    build_cover(d)
    chapter_1(d)
    chapter_2(d)
    chapter_3(d)
    chapter_4(d)
    chapter_5(d)
    chapter_6(d)
    chapter_7(d)
    chapter_8(d)
    chapter_9(d)
    chapter_10(d)
    chapter_11(d)
    chapter_12(d)
    chapter_13(d)
    chapter_14(d)
    appendix(d)
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else OUTPUT
    out.parent.mkdir(parents=True, exist_ok=True)
    d.save(str(out))
    print(f"已生成：{out}")


if __name__ == "__main__":
    main()
