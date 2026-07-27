# cursor-test

## 鞋类电商平台技术方案

方案文档（Word 格式）：`docs/鞋类电商平台技术方案.docx`

文档共 14 章加 3 个附录，覆盖总体架构、用户与账号体系、商品与库存、购物车、订单交易、支付、
高并发与性能设计、可用性与可观测性、安全风控、研发交付、实施路径与风险应对，包含 44 张表格、
核心表 DDL、库存原子扣减脚本以及下单、支付、限量发售等链路的流程示意图。

### 重新生成文档

文档由脚本生成，修改内容后重新运行脚本即可产出新的 `.docx`，不需要手工排版。

```bash
pip install python-docx
python3 tools/generate_tech_spec.py            # 输出到 docs/ 默认路径
python3 tools/generate_tech_spec.py out.docx   # 输出到指定路径
```

- `tools/docx_builder.py`：排版层，处理中文字体、标题样式、表格样式、目录域与页码。
- `tools/generate_tech_spec.py`：内容层，每章一个函数，正文里用 `**` 包裹的片段会渲染为加粗。

在 Word 中首次打开后，在目录处按 F9（或右键“更新域”）即可生成带页码的目录。
