"""绘制鞋类电商平台的技术架构图，输出高分辨率 PNG 供 Word 文档引用。

用法：python3 tools/draw_architecture.py [输出目录]
"""

import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")

import matplotlib.font_manager as fm
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
from matplotlib.patheffects import withStroke

OUT_DIR = Path(__file__).resolve().parent.parent / "docs" / "images"

INK = "#1F3B5C"
MUTED = "#5A6673"
CANVAS = "#FFFFFF"


def pick_cjk_font():
    """挑选一个可用的中文字体，避免出现方块字。"""
    preferred = [
        "Noto Sans CJK SC",
        "Source Han Sans SC",
        "WenQuanYi Micro Hei",
        "WenQuanYi Zen Hei",
        "Droid Sans Fallback",
        "Microsoft YaHei",
        "PingFang SC",
        "SimHei",
    ]
    available = {f.name for f in fm.fontManager.ttflist}
    for name in preferred:
        if name in available:
            return name
    raise RuntimeError(f"未找到可用的中文字体，已安装：{sorted(available)[:20]}")


def faux_bold(color, weight=0.7):
    """开源中文字体多数不含粗体字面，用同色描边加粗笔画来替代。"""
    return [withStroke(linewidth=weight, foreground=color)]


class Diagram:
    """以 0~100 的归一化坐标绘制分层架构图。"""

    # 按最终印刷尺寸设计：图宽约 9.9 英寸（25 厘米），插入横向页后接近 1:1 呈现，
    # 图中字号即为纸面字号，不会因缩放而变得难以辨认。
    def __init__(self, width_in=9.9, height_in=6.41):
        self.fig, self.ax = plt.subplots(figsize=(width_in, height_in))
        self.ax.set_xlim(0, 100)
        self.ax.set_ylim(0, 100)
        self.ax.axis("off")
        self.fig.patch.set_facecolor(CANVAS)
        self._fit_checks = []

    def check_fit(self, artist, max_width, where):
        """登记一处文字，稍后按实际渲染宽度校验是否会溢出所在容器。"""
        self._fit_checks.append((artist, max_width, where))

    def validate(self, fill_ratio=0.95):
        """文字超出容器只会在成图上悄悄错位，因此显式校验并报错。"""
        renderer = self.fig.canvas.get_renderer()
        inv = self.ax.transData.inverted()
        overflow = []
        for artist, max_width, where in self._fit_checks:
            box = artist.get_window_extent(renderer)
            (x0, _), (x1, _) = inv.transform([[box.x0, box.y0], [box.x1, box.y1]])
            used = x1 - x0
            if used > max_width * fill_ratio:
                overflow.append((used / max_width, where, artist.get_text()))
        if overflow:
            overflow.sort(reverse=True)
            detail = "；".join(
                f"{where}“{text.splitlines()[0]}”占容器宽度 {ratio:.0%}"
                for ratio, where, text in overflow[:6]
            )
            raise ValueError(
                f"{len(overflow)} 处文字会溢出容器，请缩短文案、减少列数或调小字号：{detail}"
            )

    def box(self, x, y, w, h, text, face, edge, fg="#233240", size=10.5,
            bold=False, radius=0.9, lw=1.1, zorder=3):
        patch = FancyBboxPatch(
            (x, y), w, h,
            boxstyle=f"round,pad=0,rounding_size={radius}",
            facecolor=face, edgecolor=edge, linewidth=lw, zorder=zorder,
        )
        self.ax.add_patch(patch)
        if text:
            return self.ax.text(
                x + w / 2, y + h / 2, text,
                ha="center", va="center", fontsize=size, color=fg,
                zorder=zorder + 1, linespacing=1.45,
                path_effects=faux_bold(fg) if bold else None,
            )
        return patch

    def band(self, y, h, title, subtitle, rows, face, edge, chip, title_fg="#FFFFFF"):
        """绘制一个层：左侧标题块 + 右侧若干组件块，rows 为按行分组的组件名列表。"""
        band_x, band_w = 2.0, 72.0
        title_w = 11.5
        self.box(band_x, y, band_w, h, "", face, edge, radius=1.0, lw=1.2, zorder=2)
        self.box(band_x, y, title_w, h, "", INK, INK, radius=1.0, lw=1.2, zorder=3)
        self.ax.text(
            band_x + title_w / 2, y + h / 2 + (1.0 if subtitle else 0), title,
            ha="center", va="center", fontsize=11.5, color=title_fg,
            zorder=5, path_effects=faux_bold(title_fg, 0.9),
        )
        if subtitle:
            self.ax.text(
                band_x + title_w / 2, y + h / 2 - 2.2, subtitle,
                ha="center", va="center", fontsize=8.2, color="#B9C6D6", zorder=5,
            )

        inner_x = band_x + title_w + 1.6
        inner_w = band_w - title_w - 3.2
        gap_y, pad_y = 1.3, 1.5
        row_h = (h - 2 * pad_y - gap_y * (len(rows) - 1)) / len(rows)
        for r_i, row in enumerate(rows):
            row_y = y + h - pad_y - row_h - r_i * (row_h + gap_y)
            gap_x = 1.3
            item_w = (inner_w - gap_x * (len(row) - 1)) / len(row)
            for c_i, label in enumerate(row):
                artist = self.box(
                    inner_x + c_i * (item_w + gap_x), row_y, item_w, row_h,
                    label, chip, edge, size=9.6, radius=0.7, lw=0.9, zorder=4,
                )
                self.check_fit(artist, item_w, f"{title}组件")

    def side_panel(self, y, h, title, groups, face, edge, chip):
        panel_x, panel_w = 76.5, 21.5
        self.box(panel_x, y, panel_w, h, "", face, edge, radius=1.0, lw=1.2, zorder=2)
        self.box(panel_x, y + h - 4.6, panel_w, 4.6, title, INK, INK,
                 fg="#FFFFFF", size=11.0, bold=True, radius=1.0, zorder=3)
        pad, gap = 1.4, 1.2
        avail_h = h - 4.6 - 2 * pad
        block_h = (avail_h - gap * (len(groups) - 1)) / len(groups)
        for i, (name, items) in enumerate(groups):
            block_y = y + h - 4.6 - pad - block_h - i * (block_h + gap)
            self.box(panel_x + pad, block_y, panel_w - 2 * pad, block_h, "",
                     chip, edge, radius=0.7, lw=0.9, zorder=4)
            self.check_fit(self.ax.text(
                panel_x + panel_w / 2, block_y + block_h - 1.9, name,
                ha="center", va="center", fontsize=9.8, color=INK,
                zorder=5, path_effects=faux_bold(INK),
            ), panel_w - 2 * pad, "支撑体系标题")
            self.check_fit(self.ax.text(
                panel_x + panel_w / 2, block_y + (block_h - 2.6) / 2, items,
                ha="center", va="center", fontsize=8.4, color=MUTED,
                zorder=5, linespacing=1.5,
            ), panel_w - 2 * pad, "支撑体系条目")

    def down_arrow(self, x, y_top, y_bottom, color="#7A8899"):
        self.ax.add_patch(FancyArrowPatch(
            (x, y_top), (x, y_bottom),
            arrowstyle="-|>", mutation_scale=15, linewidth=1.7,
            color=color, zorder=6, shrinkA=0, shrinkB=0,
        ))

    def save(self, path, dpi=220):
        self.fig.savefig(path, dpi=dpi, bbox_inches="tight", pad_inches=0.12,
                         facecolor=CANVAS)
        plt.close(self.fig)
        return path


def build(out_dir: Path):
    font = pick_cjk_font()
    plt.rcParams["font.family"] = font
    plt.rcParams["axes.unicode_minus"] = False

    d = Diagram()

    d.check_fit(d.ax.text(
        50, 97.6, "鞋类垂直电商平台 · 技术架构图", ha="center", va="center",
        fontsize=18, color=INK, path_effects=faux_bold(INK, 1.1)), 96.0, "主标题")
    d.check_fit(d.ax.text(
        50, 94.0,
        "自上而下七层分层架构，右侧为贯穿各层的支撑体系；层间只允许自上而下依赖，禁止跨层访问存储",
        ha="center", va="center", fontsize=9.6, color=MUTED), 96.0, "副标题")

    # (高度, 层名, 副标题, 组件行, 底色, 描边色, 组件色)；纵向位置自上而下自动排布
    layers = [
        (8.4, "客户端层", "多端接入",
         [["iOS App", "Android App", "微信小程序", "H5 移动站", "PC 站"],
          ["商家后台", "运营后台", "客服工作台", "WMS 对接", "开放 API"]],
         "#EEF3F9", "#C4D2E2", "#FFFFFF"),
        (8.4, "接入层", "流量入口",
         [["DNS 智能解析", "DDoS 清洗", "WAF 应用防火墙"],
          ["CDN 图片加速", "SLB 负载均衡", "动态加速与就近接入"]],
         "#EAF1F7", "#BBCEE0", "#FFFFFF"),
        (6.6, "网关层", "APISIX",
         [["统一鉴权", "路由转发", "限流熔断", "灰度分流", "签名校验", "日志埋点"]],
         "#E4EEF6", "#A8C2D8", "#FFFFFF"),
        (16.6, "业务服务层", "按域拆分",
         [["用户中心", "商品服务", "搜索服务", "购物车服务", "订单服务"],
          ["支付服务", "库存中心", "营销服务", "限量发售", "履约服务"],
          ["售后服务", "内容与评价", "推荐服务", "商家服务", "结算服务"]],
         "#E6F0EA", "#A9C9B6", "#FFFFFF"),
        (9.4, "中台能力层", "跨业务复用",
         [["计价引擎", "支付网关", "风控引擎", "库存扣减内核"],
          ["消息中心", "文件与影像服务", "任务调度", "尺码与码表服务"]],
         "#FBF2E4", "#DEC69B", "#FFFFFF"),
        (9.6, "数据存储层", "存储与检索",
         [["MySQL 分库分表", "Redis Cluster", "RocketMQ", "Elasticsearch"],
          ["ClickHouse", "对象存储 OSS", "数据仓库", "特征存储"]],
         "#F3EDF8", "#C9B6DC", "#FFFFFF"),
        (7.2, "基础设施层", "运行底座",
         [["Kubernetes", "多可用区部署", "弹性伸缩 HPA", "镜像与制品库"]],
         "#EFF1F4", "#C3C9D2", "#FFFFFF"),
    ]

    stack_top, gap = 91.5, 2.8
    cursor = stack_top
    gaps = []
    for h, title, subtitle, rows, face, edge, chip in layers:
        y = cursor - h
        d.band(y, h, title, subtitle, rows, face, edge, chip)
        cursor = y - gap
        gaps.append((y, y - gap))
    stack_bottom = cursor + gap
    for x in (30.0, 55.0):
        for top, bottom in gaps[:-1]:
            d.down_arrow(x, top - 0.1, bottom + 0.1)

    d.side_panel(
        stack_bottom, stack_top - stack_bottom, "支撑体系",
        [
            ("服务治理", "Nacos 注册与配置中心\nSentinel 限流熔断\nSeata 事务协调"),
            ("可观测性", "Prometheus + Grafana\nSkyWalking 链路追踪\nELK / Loki 日志"),
            ("安全与合规", "密钥管理 KMS\n数据加密与脱敏\n权限审计与留痕"),
            ("研发交付", "Git + CI / CD 流水线\n金丝雀与蓝绿发布\n特性开关与配置灰度"),
            ("质量保障", "全链路压测（影子库）\n混沌工程演练\n自动化回归"),
        ],
        "#EDF0F4", "#C3C9D2", "#FFFFFF",
    )

    for y, note in [
        (5.2, "关键约定：核心链路只依赖必要服务，弱依赖一律异步化并可降级；"
              "库存扣减由库存中心唯一负责；金额以“分”为单位整型运算。"),
        (1.9, "流量特征：读请求经 CDN 与多级缓存拦截约 95%，写请求走最短同步链路；"
              "限量发售服务独立部署，与常规交易物理隔离。"),
    ]:
        d.check_fit(d.ax.text(2.0, y, note, ha="left", va="center",
                              fontsize=8.6, color=MUTED), 96.0, "脚注")

    d.validate()
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / "architecture.png"
    d.save(path)
    print(f"已生成：{path}（中文字体：{font}）")
    return path


if __name__ == "__main__":
    build(Path(sys.argv[1]) if len(sys.argv) > 1 else OUT_DIR)
